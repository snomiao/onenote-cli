//! Writing MSAL's token cache, ~/.onenote-cli/msal-cache.json.
//!
//! The file holds the refresh token, and the sign-in service may give out a
//! new one for the old at any time: a file that is lost, cut off or
//! overwritten with an older one signs the user out. The TypeScript writes it
//! with `writeFile`, which empties the file first. Here:
//!
//! - `Keeper::open` finds out, before anything is asked of the sign-in
//!   service, that the file can be replaced: it takes the lock, and makes the
//!   new file beside the old one with room for what is to come, on the disk.
//!   What is in the way is found out then, with nothing asked and nothing
//!   changed. Where the TypeScript could still write into the file itself (a
//!   file of another owner, one with a second name) it is `HandBack`. Where
//!   it could not either (a full disk, a file that is read-only) it is an
//!   error: the TypeScript would trade the refresh token in all the same, and
//!   then lose the new one, or cut the file off.
//! - `Keeper::settle` fills the new file, waits until it is on the disk, looks
//!   whether the old one is still the one the new was made from (if not, it is
//!   made again), and puts it in the place of the old one in one step
//!   (`rename`), so that a reader sees the one or the other, whole, and so
//!   does a machine that lost its power. The file keeps its owner, only the
//!   owner may read it, and a link stays a link. Where a file cannot be put in
//!   its place although it can be written (it is a mount of its own, as in a
//!   container), its text is written into it, as the TypeScript does.
//!   A command that is killed between these steps leaves the new file, and
//!   in it perhaps the only refresh token that still works: the next one to
//!   take the lock takes from it what the cache has only in an older form
//!   (`recover`), and signing out removes it (`discard`).
//! - The lock keeps two of these binaries apart: the second waits, then reads
//!   what the first has written, and usually has nothing left to ask. The
//!   TypeScript takes no lock; for it, as in MSAL, the file is read again just
//!   before it is written, and once more before it is put in place. The lock is on the directory (a file that is gone
//!   when it is closed, on Windows), so it leaves nothing behind and ends with
//!   the process, however that ends.
//! - `Shield`: Ctrl-C, a closed terminal and a polite `kill` wait for the
//!   moment between the answer and the file.

use std::fs::{self, File, OpenOptions};
use std::io::{self, Seek, Write};
use std::path::{Path, PathBuf};
use std::time::{Duration, Instant};

use crate::auth;
use crate::console::{self, Errors};
use crate::graph::Fail;
use crate::HandBack;

/// How long a request to the sign-in service may take (login.rs): as long as
/// bun's fetch waits for a server that is silent.
pub const ANSWER_TIMEOUT: Duration = Duration::from_secs(300);

/// Longer than that, so that a lock is given up on only when something is
/// wrong.
pub const LOCK_TIMEOUT: Duration = Duration::from_secs(ANSWER_TIMEOUT.as_secs() + 30);

/// After this long a command that waits for the lock says so.
const QUIET: Duration = Duration::from_secs(3);

/// Room for new entries, beside twice the size of the file. The tokens of one
/// account are about 6 KB.
const ROOM: usize = 64 * 1024;

pub struct Keeper {
    /// The file as it was named.
    named: PathBuf,
    /// The file itself, behind any link.
    path: PathBuf,
    /// The new one beside it.
    next: PathBuf,
    file: Option<File>,
    _lock: File,
}

/// Holds the lock on the cache in `dir`.
#[cfg(unix)]
fn try_lock(dir: &Path) -> io::Result<Option<File>> {
    let file = File::open(dir)?;
    match file.try_lock() {
        Ok(()) => Ok(Some(file)),
        Err(fs::TryLockError::WouldBlock) => Ok(None),
        Err(fs::TryLockError::Error(error)) => Err(error),
    }
}

/// A file nobody else can open, which the system removes when it is closed.
#[cfg(windows)]
fn try_lock(dir: &Path) -> io::Result<Option<File>> {
    use std::os::windows::fs::OpenOptionsExt;
    const DELETE_ON_CLOSE: u32 = 0x0400_0000;
    const READ_WRITE_DELETE: u32 = 0xC001_0000;
    match OpenOptions::new().read(true).write(true).create(true).access_mode(READ_WRITE_DELETE).share_mode(0).custom_flags(DELETE_ON_CLOSE).open(dir.join("msal-cache.json.lock")) {
        Ok(file) => Ok(Some(file)),
        // ERROR_SHARING_VIOLATION; ERROR_ACCESS_DENIED while it is going.
        Err(error) if matches!(error.raw_os_error(), Some(32 | 5)) => Ok(None),
        Err(error) => Err(error),
    }
}

fn lock(dir: &Path, patience: Duration, mut errors: Option<Errors>) -> Result<File, HandBack> {
    let started = Instant::now();
    loop {
        match try_lock(dir) {
            Ok(Some(file)) => return Ok(file),
            Ok(None) if started.elapsed() < patience => std::thread::sleep(Duration::from_millis(25)),
            _ => return Err(HandBack),
        }
        if started.elapsed() > QUIET {
            if let Some(errors) = errors.take() {
                let _ = io::stderr().write_all(console::error_text(errors, "Waiting for another onenote command, which is renewing the sign-in...").as_bytes());
            }
        }
    }
}

/// Where the cache file is, behind any link, or would be made; and the new
/// one beside it.
fn places(named: &Path) -> io::Result<(PathBuf, PathBuf)> {
    let name = named.file_name().ok_or(io::ErrorKind::InvalidInput)?;
    let path = match fs::symlink_metadata(named) {
        Err(error) if error.kind() == io::ErrorKind::NotFound => fs::canonicalize(named.parent().ok_or(io::ErrorKind::InvalidInput)?)?.join(name),
        _ => fs::canonicalize(named)?,
    };
    let mut next = path.file_name().ok_or(io::ErrorKind::InvalidInput)?.to_os_string();
    next.push(".new");
    Ok((path.with_file_name(next), path))
}

/// `auth logout --all`: removes the cache, and gives whether there was one.
/// It does not wait for the lock. The new file goes first: a command that is
/// refreshing the sign-in right now then cannot put it in place any more,
/// and one that has not got its answer yet finds the cache gone. And it goes
/// once more after the cache, for a command that has made it in between.
pub fn discard(named: &Path) -> bool {
    let next = places(named).map(|(next, _)| next);
    let remove_new = || {
        if let Ok(next) = &next {
            let _ = fs::remove_file(next);
        }
    };
    remove_new();
    let removed = fs::remove_file(named).is_ok();
    remove_new();
    removed
}

/// Whether there is a new file beside the cache: one that a killed command
/// left, or that another command is about to use. `Keeper::open` looks after
/// it.
pub fn leftover(named: &Path) -> bool {
    places(named).is_ok_and(|(next, _)| fs::symlink_metadata(next).is_ok())
}

/// Why the file cannot be replaced.
enum Trouble {
    /// The TypeScript can write it.
    HandBack,
    /// Nor can the TypeScript.
    Error(io::Error),
}

impl Keeper {
    /// Takes the lock on the cache file, waiting for it as long as
    /// `patience` says, and says so if there are `errors` to say it with.
    /// `settle` needs `prepare` first.
    pub fn open(named: &Path, patience: Duration, errors: Option<Errors>) -> Result<Keeper, HandBack> {
        let (next, path) = places(named).map_err(|_| HandBack)?;
        let lock = lock(path.parent().ok_or(HandBack)?, patience, errors)?;
        let keeper = Keeper { named: named.to_path_buf(), next, path, file: None, _lock: lock };
        keeper.recover();
        Ok(keeper)
    }

    /// Looks after a new file that a killed command left. Whoever holds the
    /// lock is the only one to use it. If it was filled, the cache gets from
    /// it the tokens it has only in an older form (`auth::recovered`);
    /// otherwise, or without a cache (signed out), it is removed.
    fn recover(&self) {
        let Ok(new) = fs::symlink_metadata(&self.next) else { return };
        let text = || {
            let left = fs::read_to_string(&self.next).ok().filter(|_| new.is_file())?;
            let cache = fs::read(&self.path).ok()?;
            auth::recovered(&String::from_utf8_lossy(&cache), &left)
        };
        let filled = text().is_some_and(|text| OpenOptions::new().write(true).open(&self.next).and_then(|file| fill(file, &text)).and_then(|()| self.place(&text)).is_ok());
        if !filled {
            let _ = fs::remove_file(&self.next);
        }
    }

    /// Makes the new file, with room on the disk. `HandBack` when the file
    /// cannot be replaced by one that is like it, but written into; an error
    /// when it cannot be written at all.
    pub fn prepare(&mut self) -> Result<(), Fail> {
        self.make().map_err(|trouble| {
            self.file = None;
            let _ = fs::remove_file(&self.next);
            match trouble {
                Trouble::HandBack => Fail::HandBack,
                Trouble::Error(error) => Fail::Error(format!("The sign-in in {} has to be changed, but cannot be saved: {error}. Nothing was changed, and no token was asked for.", self.named.display())),
            }
        })
    }

    fn make(&mut self) -> Result<(), Trouble> {
        use io::ErrorKind::{NotFound, PermissionDenied, ReadOnlyFilesystem};
        // The TypeScript would write into the file, so it has to be writable.
        // (There is none after `auth logout --all` in another terminal.)
        let old = match OpenOptions::new().read(true).write(true).open(&self.path).and_then(|file| file.metadata()) {
            Ok(is) if is.is_file() => Some(is),
            Err(error) if error.kind() == NotFound => None,
            Err(error) if matches!(error.kind(), PermissionDenied | ReadOnlyFilesystem) => return Err(Trouble::Error(error)),
            _ => return Err(Trouble::HandBack),
        };
        let mut options = OpenOptions::new();
        options.write(true).create_new(true);
        #[cfg(unix)]
        std::os::unix::fs::OpenOptionsExt::mode(&mut options, 0o600);
        let mut new = options.open(&self.next).map_err(|error| {
            // The directory is read-only, the file is not. The TypeScript
            // writes `.keep` first, and the file only if that worked.
            let kept = || OpenOptions::new().write(true).open(self.named.with_file_name(".keep")).is_ok();
            if error.kind() == PermissionDenied && old.is_some() && kept() {
                Trouble::HandBack
            } else {
                Trouble::Error(error)
            }
        })?;
        let room = vec![b' '; old.as_ref().map_or(0, |is| is.len() as usize) * 2 + ROOM];
        new.write_all(&room).map_err(Trouble::Error)?;
        #[cfg(unix)]
        if let Some(is) = &old {
            use std::os::unix::fs::{fchown, MetadataExt};
            // A second name of the file would keep the old tokens.
            if is.nlink() != 1 {
                return Err(Trouble::HandBack);
            }
            let ours = new.metadata().map_err(|_| Trouble::HandBack)?;
            if (ours.uid(), ours.gid()) != (is.uid(), is.gid()) {
                fchown(&new, Some(is.uid()), Some(is.gid())).map_err(|_| Trouble::HandBack)?;
            }
        }
        new.sync_all().map_err(Trouble::Error)?;
        self.file = Some(new);
        Ok(())
    }

    /// Puts what `make` gives in the place of the file: `make` reads the file
    /// and works out what it has to be. A program that takes no lock may
    /// change the file while the new one goes to the disk, which takes a
    /// moment; then `make` is asked again. `Ok(false)` when `make` finds
    /// nothing to write. On failure the file is as it was.
    pub fn settle(&mut self, mut make: impl FnMut() -> Result<Option<String>, String>) -> Result<bool, String> {
        let mut file = self.file.take();
        let mut turn = 0;
        let settled = loop {
            let before = fs::read(&self.path).ok();
            let text = match make() {
                Ok(Some(text)) => text,
                Ok(None) => break Ok(false),
                Err(why) => break Err(why),
            };
            let Some(open) = file.take().map_or_else(|| OpenOptions::new().write(true).open(&self.next), Ok).map_err(|error| error.to_string()).ok() else {
                break Err("its new file is gone".to_string());
            };
            if let Err(error) = fill(open, &text) {
                break Err(error.to_string());
            }
            turn += 1;
            if turn < MOST_TURNS && fs::read(&self.path).ok() != before {
                continue;
            }
            return self.place(&text).map(|()| true).map_err(|error| error.to_string());
        };
        let _ = fs::remove_file(&self.next);
        settled
    }

    /// `settle` for a new sign-in. When every account is signed out in
    /// another terminal while it is under way, the new file is taken away
    /// too. That holds for the accounts there were, not for the one the user
    /// is signing in just now: a new file is made for it.
    pub fn settle_anyway(&mut self, mut make: impl FnMut() -> Result<Option<String>, String>) -> Result<bool, String> {
        for _ in 0..3 {
            // Before it is asked for, and again once it is there to be used.
            let gone = fs::symlink_metadata(&self.next).is_err();
            if gone && self.make().is_err() {
                break;
            }
            match self.settle(&mut make) {
                Err(_) if fs::symlink_metadata(&self.next).is_err() && fs::symlink_metadata(&self.path).is_err() => {}
                settled => return settled,
            }
        }
        self.settle(make)
    }

    /// The new file, which has `text` in it and is on the disk, takes the
    /// place of the cache. Where it cannot, the text is written into the
    /// cache. If that does not work either, the new file is left: the next
    /// command tries again (`recover`).
    fn place(&self, text: &str) -> io::Result<()> {
        if let Err(error) = rename(&self.next, &self.path) {
            // Taken away: every account was signed out. That holds.
            if fs::symlink_metadata(&self.next).is_err() {
                return Err(error);
            }
            return match write_into(&self.path, text) {
                Ok(()) => {
                    // Where it cannot be removed, it is at least empty.
                    let _ = OpenOptions::new().write(true).truncate(true).open(&self.next);
                    let _ = fs::remove_file(&self.next);
                    Ok(())
                }
                Err(_) => {
                    if fs::symlink_metadata(&self.path).is_err() {
                        let _ = fs::remove_file(&self.next);
                    }
                    Err(error)
                }
            };
        }
        // The new name is on the disk too. Where that cannot be asked for,
        // the file is in place all the same.
        #[cfg(unix)]
        if let Some(Ok(dir)) = self.path.parent().map(File::open) {
            let _ = dir.sync_all();
        }
        Ok(())
    }
}

/// How often `settle` makes the file anew before it takes what it has.
const MOST_TURNS: usize = 50;

/// Writes the text into the file there is; none is made.
fn write_into(path: &Path, text: &str) -> io::Result<()> {
    let file = OpenOptions::new().write(true).open(path)?;
    #[cfg(unix)]
    let _ = file.set_permissions(<fs::Permissions as std::os::unix::fs::PermissionsExt>::from_mode(0o600));
    fill(file, text)
}

fn fill(mut file: File, text: &str) -> io::Result<()> {
    file.rewind()?;
    file.write_all(text.as_bytes())?;
    file.set_len(text.len() as u64)?;
    file.sync_all()
}

/// On Windows a file cannot be replaced while another program has it open (a
/// virus scanner, a command that reads it): that is over in a moment.
fn rename(from: &Path, to: &Path) -> io::Result<()> {
    #[cfg(test)]
    if tests::MOUNTED.get() {
        return Err(io::ErrorKind::ResourceBusy.into());
    }
    let mut tries = 0;
    loop {
        match fs::rename(from, to) {
            Err(_) if cfg!(windows) && tries < 100 => {
                tries += 1;
                std::thread::sleep(Duration::from_millis(50));
            }
            done => return done,
        }
    }
}

impl Drop for Keeper {
    fn drop(&mut self) {
        // Not used: the refresh was refused, or nothing had to be written.
        if self.file.take().is_some() {
            let _ = fs::remove_file(&self.next);
        }
    }
}

/// The empty file that says the directory is kept (`ensureDir` in
/// src/auth.ts, which runs before every write of the cache).
pub fn keep_file(path: &Path) {
    let _ = fs::write(path.with_file_name(".keep"), "");
}

/// While it lives, SIGINT, SIGTERM and SIGHUP are looked after: until
/// `hold`, they end the process as always (and the new file beside the cache
/// is left, which the next refresh looks after); from then on they wait until the
/// shield is dropped. A signal that was ignored before (`nohup`) stays
/// ignored.
#[cfg(unix)]
pub struct Shield {
    old: Vec<(libc::c_int, libc::sighandler_t)>,
}

#[cfg(unix)]
mod signals {
    use std::sync::atomic::{AtomicBool, AtomicI32, Ordering::SeqCst};

    pub static HELD: AtomicBool = AtomicBool::new(false);
    pub static CAME: AtomicI32 = AtomicI32::new(0);

    pub extern "C" fn arrived(signal: libc::c_int) {
        if HELD.load(SeqCst) {
            CAME.store(signal, SeqCst);
        } else {
            // SAFETY: both may be called in a signal handler. The signal is
            // blocked until the handler returns, and then ends the process.
            unsafe {
                libc::signal(signal, libc::SIG_DFL);
                libc::raise(signal);
            }
        }
    }
}

#[cfg(unix)]
impl Shield {
    pub fn new() -> Shield {
        let handler = signals::arrived as extern "C" fn(libc::c_int) as libc::sighandler_t;
        let mut old = Vec::new();
        for signal in [libc::SIGINT, libc::SIGTERM, libc::SIGHUP] {
            // SAFETY: the handler above does only what a handler may.
            unsafe {
                match libc::signal(signal, handler) {
                    libc::SIG_IGN => {
                        libc::signal(signal, libc::SIG_IGN);
                    }
                    libc::SIG_ERR => {}
                    before => old.push((signal, before)),
                }
            }
        }
        Shield { old }
    }

    /// The answer is there: from now on, what comes has to wait.
    pub fn hold(&self) {
        signals::HELD.store(true, std::sync::atomic::Ordering::SeqCst);
    }
}

#[cfg(unix)]
impl Drop for Shield {
    fn drop(&mut self) {
        use std::sync::atomic::Ordering::SeqCst;
        for (signal, before) in self.old.drain(..) {
            // SAFETY: puts back what `new` found.
            unsafe { libc::signal(signal, before) };
        }
        signals::HELD.store(false, SeqCst);
        let came = signals::CAME.swap(0, SeqCst);
        if came != 0 {
            // SAFETY: the handler is the one from before again.
            unsafe { libc::raise(came) };
        }
    }
}

/// Not on Windows: there Ctrl-C ends the process at once.
#[cfg(not(unix))]
pub struct Shield;

#[cfg(not(unix))]
impl Shield {
    pub fn new() -> Shield {
        Shield
    }
    pub fn hold(&self) {}
}

#[cfg(test)]
mod tests {
    use super::*;

    thread_local! {
        /// Whether a file cannot be put in the cache's place, as when the
        /// cache is a mount of its own.
        pub static MOUNTED: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
    }

    /// A cache with `text` in it, in a directory that goes with it.
    struct Home(PathBuf);

    impl Home {
        fn new(name: &str, text: &str) -> Home {
            let dir = std::env::temp_dir().join(format!("onenote-persist-{}-{name}", std::process::id()));
            fs::create_dir_all(&dir).unwrap();
            fs::write(dir.join("msal-cache.json"), text).unwrap();
            Home(dir)
        }
        fn cache(&self) -> PathBuf {
            self.0.join("msal-cache.json")
        }
        fn read(&self) -> String {
            fs::read_to_string(self.cache()).unwrap()
        }
        fn keeper(&self) -> Keeper {
            let mut keeper = Keeper::open(&self.cache(), Duration::from_secs(5), None).unwrap();
            keeper.prepare().unwrap();
            keeper
        }
    }

    impl Drop for Home {
        fn drop(&mut self) {
            let _ = fs::remove_dir_all(&self.0);
        }
    }

    #[test]
    fn what_another_program_writes_until_the_last_moment_stays() {
        let home = Home::new("late", "one");
        let mut turns = 0;
        // It writes when the new text is made, but not in place yet; twice.
        let done = home.keeper().settle(|| {
            let text = format!("{} and mine", home.read());
            turns += 1;
            if turns < 3 {
                fs::write(home.cache(), format!("theirs {turns}")).unwrap();
            }
            Ok(Some(text))
        });
        assert_eq!((done, turns, home.read().as_str()), (Ok(true), 3, "theirs 2 and mine"));
        assert!(!leftover(&home.cache()));
    }

    #[test]
    fn a_cache_that_is_removed_until_the_last_moment_stays_away() {
        let home = Home::new("gone", "one");
        let done = home.keeper().settle(|| match fs::read_to_string(home.cache()) {
            Ok(text) => {
                assert!(discard(&home.cache()));
                Ok(Some(text))
            }
            Err(_) => Ok(None),
        });
        assert_eq!(done, Ok(false));
        assert!(!home.cache().exists() && !leftover(&home.cache()));
    }

    #[test]
    fn a_new_sign_in_is_kept_when_everybody_else_is_signed_out() {
        // Before the new text is made, and while it is on its way.
        for late in [false, true] {
            let home = Home::new("anew", "one");
            let mut keeper = home.keeper();
            if !late {
                assert!(discard(&home.cache()));
            }
            let mut signed_out = !late;
            let done = keeper.settle_anyway(|| {
                let text = fs::read_to_string(home.cache()).unwrap_or_default();
                if !signed_out {
                    signed_out = discard(&home.cache());
                }
                Ok(Some(format!("{text}mine")))
            });
            assert_eq!((done, home.read().as_str()), (Ok(true), "mine"), "{late}");
            #[cfg(unix)]
            assert_eq!(std::os::unix::fs::PermissionsExt::mode(&fs::metadata(home.cache()).unwrap().permissions()) & 0o777, 0o600);
            drop(keeper);
            assert!(!leftover(&home.cache()));
        }
    }

    #[test]
    fn a_cache_that_cannot_be_replaced_is_written_into() {
        let home = Home::new("mounted", "a longer text than the new one");
        MOUNTED.set(true);
        let done = home.keeper().settle(|| Ok(Some("new".into())));
        assert_eq!((done, home.read().as_str()), (Ok(true), "new"));
        assert!(!leftover(&home.cache()));

        // Not one that was removed, together with the new file.
        let done = home.keeper().settle(|| {
            discard(&home.cache());
            Ok(Some("new".into()))
        });
        MOUNTED.set(false);
        assert!(done.is_err());
        assert!(!home.cache().exists() && !leftover(&home.cache()));
    }

    #[cfg(unix)]
    #[test]
    fn only_its_owner_may_read_the_cache() {
        use std::os::unix::fs::PermissionsExt;
        let home = Home::new("mode", "one");
        for mounted in [false, true] {
            fs::set_permissions(home.cache(), fs::Permissions::from_mode(0o644)).unwrap();
            MOUNTED.set(mounted);
            home.keeper().settle(|| Ok(Some("new".into()))).unwrap();
            MOUNTED.set(false);
            assert_eq!(fs::metadata(home.cache()).unwrap().permissions().mode() & 0o777, 0o600);
        }
    }
}
