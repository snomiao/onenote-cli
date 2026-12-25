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
//!   Whatever is in the way (a full disk, a directory that is not writable, a
//!   file of another owner) is then `HandBack`, with nothing asked and
//!   nothing changed.
//! - `Keeper::replace` fills the new file, waits until it is on the disk, and
//!   puts it in the place of the old one in one step (`rename`), so that a
//!   reader sees the one or the other, whole, and so does a machine that lost
//!   its power. The file keeps its mode and owner, and a link stays a link.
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

use crate::HandBack;

/// Longer than a request to the sign-in service may take (login.rs), so that
/// a lock is given up on only when something is wrong.
const LOCK_TIMEOUT: Duration = Duration::from_secs(150);

/// Room for new entries, beside twice the size of the file. The tokens of one
/// account are about 6 KB.
const ROOM: usize = 64 * 1024;

pub struct Keeper {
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

fn lock(dir: &Path) -> Result<File, HandBack> {
    let started = Instant::now();
    loop {
        match try_lock(dir) {
            Ok(Some(file)) => return Ok(file),
            Ok(None) if started.elapsed() < LOCK_TIMEOUT => std::thread::sleep(Duration::from_millis(25)),
            _ => return Err(HandBack),
        }
    }
}

impl Keeper {
    /// Takes the lock on the cache file, which has to be there. `replace`
    /// needs `prepare` first.
    pub fn open(path: &Path) -> Result<Keeper, HandBack> {
        let path = fs::canonicalize(path).map_err(|_| HandBack)?;
        let dir = path.parent().ok_or(HandBack)?;
        let lock = lock(dir)?;
        let mut name = path.file_name().ok_or(HandBack)?.to_os_string();
        name.push(".new");
        Ok(Keeper { next: path.with_file_name(name), path, file: None, _lock: lock })
    }

    /// Makes the new file, with room on the disk. `HandBack` when the file
    /// cannot be replaced by one that is like it.
    pub fn prepare(&mut self) -> Result<(), HandBack> {
        // One left by a process that was killed. Whoever holds the lock is
        // the only one to use it.
        let _ = fs::remove_file(&self.next);
        self.make().map_err(|_| {
            self.file = None;
            let _ = fs::remove_file(&self.next);
            HandBack
        })
    }

    fn make(&mut self) -> io::Result<()> {
        // The TypeScript would write into the file, so it has to be writable.
        let old = OpenOptions::new().read(true).write(true).open(&self.path)?;
        let is = old.metadata()?;
        if !is.is_file() {
            return Err(io::ErrorKind::InvalidInput.into());
        }
        let mut options = OpenOptions::new();
        options.write(true).create_new(true);
        #[cfg(unix)]
        std::os::unix::fs::OpenOptionsExt::mode(&mut options, 0o600);
        let mut new = options.open(&self.next)?;
        #[cfg(unix)]
        {
            use std::os::unix::fs::{fchown, MetadataExt, PermissionsExt};
            // A second name of the file would keep the old tokens.
            if is.nlink() != 1 {
                return Err(io::ErrorKind::Unsupported.into());
            }
            let ours = new.metadata()?;
            if (ours.uid(), ours.gid()) != (is.uid(), is.gid()) {
                fchown(&new, Some(is.uid()), Some(is.gid()))?;
            }
            new.set_permissions(fs::Permissions::from_mode(is.mode() & 0o7777))?;
        }
        let room = vec![b' '; is.len() as usize * 2 + ROOM];
        new.write_all(&room)?;
        new.sync_all()?;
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

    /// The path, for a message.
    pub fn path(&self) -> &Path {
        &self.path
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
/// is left, which the next refresh removes); from then on they wait until the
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
