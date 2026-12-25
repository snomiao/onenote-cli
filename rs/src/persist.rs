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
//! - `Keeper::replace` fills the new file, waits until it is on the disk, and
//!   puts it in the place of the old one in one step (`rename`), so that a
//!   reader sees the one or the other, whole, and so does a machine that lost
//!   its power. The file keeps its mode and owner, and a link stays a link.
//!   A command that is killed between the two steps leaves the new file, and
//!   in it perhaps the only refresh token that still works: the next one to
//!   take the lock puts it in its place (`recover`), and `auth logout --all`
//!   removes it (`discard`).
//! - The lock keeps two of these binaries apart: the second waits, then reads
//!   what the first has written, and usually has nothing left to ask. The
//!   TypeScript takes no lock; for it, as in MSAL, the file is read again just
//!   before it is written. The lock is on the directory (a file that is gone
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

/// Longer than a request to the sign-in service may take (login.rs), so that
/// a lock is given up on only when something is wrong.
pub const LOCK_TIMEOUT: Duration = Duration::from_secs(150);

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
/// and one that has not got its answer yet finds the cache gone.
pub fn discard(named: &Path) -> bool {
    if let Ok((next, _)) = places(named) {
        let _ = fs::remove_file(next);
    }
    fs::remove_file(named).is_ok()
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
    /// `replace` needs `prepare` first.
    pub fn open(named: &Path, patience: Duration, errors: Option<Errors>) -> Result<Keeper, HandBack> {
        let (next, path) = places(named).map_err(|_| HandBack)?;
        let lock = lock(path.parent().ok_or(HandBack)?, patience, errors)?;
        let keeper = Keeper { named: named.to_path_buf(), next, path, file: None, _lock: lock };
        keeper.recover();
        Ok(keeper)
    }

    /// Looks after a new file that a killed command left. Whoever holds the
    /// lock is the only one to use it. If it was filled, and the cache has
    /// not been written since (nor removed: signed out), it takes the
    /// cache's place; otherwise it is removed.
    fn recover(&self) {
        let Ok(new) = fs::symlink_metadata(&self.next) else { return };
        let newer = || Ok::<_, io::Error>(new.modified()? >= fs::metadata(&self.path)?.modified()?);
        let filled = || fs::read_to_string(&self.next).is_ok_and(|text| auth::holds_sign_in(&text));
        let placed = new.is_file()
            && newer().unwrap_or(false)
            && filled()
            && OpenOptions::new().write(true).open(&self.next).and_then(|file| file.sync_all()).and_then(|()| rename(&self.next, &self.path)).is_ok();
        if !placed {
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
            let kept = || cfg!(windows) || OpenOptions::new().write(true).open(self.named.with_file_name(".keep")).is_ok();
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
            use std::os::unix::fs::{fchown, MetadataExt, PermissionsExt};
            // A second name of the file would keep the old tokens.
            if is.nlink() != 1 {
                return Err(Trouble::HandBack);
            }
            let ours = new.metadata().map_err(|_| Trouble::HandBack)?;
            if (ours.uid(), ours.gid()) != (is.uid(), is.gid()) {
                fchown(&new, Some(is.uid()), Some(is.gid())).map_err(|_| Trouble::HandBack)?;
            }
            new.set_permissions(fs::Permissions::from_mode(is.mode() & 0o7777)).map_err(|_| Trouble::HandBack)?;
        }
        new.sync_all().map_err(Trouble::Error)?;
        self.file = Some(new);
        Ok(())
    }

    /// Puts `text` in the place of the file. On failure the file is as it was.
    pub fn replace(&mut self, text: &str) -> io::Result<()> {
        let file = self.file.take().ok_or(io::ErrorKind::NotFound)?;
        fill(file, text).and_then(|()| rename(&self.next, &self.path)).inspect_err(|_| {
            let _ = fs::remove_file(&self.next);
        })?;
        // The new name is on the disk too. Where that cannot be asked for,
        // the file is in place all the same.
        #[cfg(unix)]
        if let Some(Ok(dir)) = self.path.parent().map(File::open) {
            let _ = dir.sync_all();
        }
        Ok(())
    }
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
/// src/auth.ts, which runs before every write of the cache). On Windows the
/// TypeScript looks for the directory before the last `/`, finds none in a
/// path written with `\`, and makes the file in the working directory.
pub fn keep_file(path: &Path) {
    let keep = if cfg!(windows) { PathBuf::from(".keep") } else { path.with_file_name(".keep") };
    let _ = fs::write(keep, "");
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
