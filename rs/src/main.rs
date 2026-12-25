//! onenote-cli — Rust entry point.
//!
//! Installed from npm, this binary is the command users run. A command runs
//! here once it has been ported and a parity test shows it behaves like the
//! TypeScript; until then it is handed back to the JavaScript the package
//! still ships, so nothing changes for users.

mod js_fallback;
mod runtime;
// The commands that ask Microsoft Graph, and what they need.
mod args;
mod auth;
mod commands;
mod console;
mod export;
mod graph;
mod help;
mod json;
mod jsurl;
mod login;
mod loopback;
mod markdown;
mod online;
mod paths;
mod persist;
mod read;
mod refs;
mod regex;
mod render;
// Update notices and `onenote upgrade` (README "Updates"). Unused here: its
// `poll` and the `version_on_disk` it reads, for long-running processes,
// which onenote has none of, and `TEMPLATE`, which names the template version
// the file was copied from.
#[allow(dead_code)]
mod update_check;

// The search, and what only it needs. Linux and macOS only: see `search`
// below.
#[cfg(any(target_os = "linux", target_os = "macos"))]
mod cache;
#[cfg(any(target_os = "linux", target_os = "macos"))]
mod js;
#[cfg(any(target_os = "linux", target_os = "macos"))]
mod one;
#[cfg(any(target_os = "linux", target_os = "macos"))]
mod progress;
#[cfg(any(target_os = "linux", target_os = "macos"))]
mod query;
#[cfg(any(target_os = "linux", target_os = "macos"))]
mod search;
#[cfg(any(target_os = "linux", target_os = "macos"))]
mod sync;
#[cfg(any(target_os = "linux", target_os = "macos"))]
mod time;
#[cfg(any(target_os = "linux", target_os = "macos"))]
mod unicode;

use std::io::{IsTerminal, Write};

/// The package's JavaScript entry, relative to the package root: the file
/// `bin` names in the published package (`npm view onenote-cli bin`), which
/// bun runs as it is.
const JS_ENTRY: &str = "src/index.ts";

/// "Not mine": the invocation has to be handed to the JavaScript. Only ever
/// returned before the first output. Nothing has been changed by then
/// either, except that SQLite may have put its `-shm` and `-wal` files
/// beside an index it was asked to read, as it does for the TypeScript.
pub use js_fallback::HandBack;

/// `ONENOTE_CLI_NO_NATIVE=1` hands every command back to the JavaScript: the way
/// out for a user if a ported command misbehaves.
fn native() -> bool {
    std::env::var_os("ONENOTE_CLI_NO_NATIVE").is_none()
}

/// What a ported command needs to know about the machine.
struct Machine {
    /// The package directory: the JavaScript lives there, and so do the
    /// search index and the caches.
    package_root: std::path::PathBuf,
    /// `process.stdout.isTTY`: on a terminal the TypeScript colours its
    /// output and makes titles clickable.
    terminal: bool,
}

/// The machine, when it is in a state the ported commands were compared in:
/// installed as a package, and nothing set up that changes the JavaScript
/// runtime (see runtime.rs).
fn machine() -> Result<Machine, HandBack> {
    let terminal = std::io::stdout().is_terminal();
    // A Windows console was never compared, and what counts as a terminal
    // differs there: Rust says yes to a Git Bash window, the runtime no.
    if terminal && cfg!(windows) {
        return Err(HandBack);
    }
    let package_root = js_fallback::package_root().ok_or(HandBack)?;
    if !loadable(&package_root) {
        return Err(HandBack);
    }
    runtime::plain(&package_root)?;
    Ok(Machine { package_root, terminal })
}

/// Whether the runtime can load the program from that directory. bun 1.4.0
/// cannot when the path, or the path its links lead to, has a `?` or a `\`
/// in it (it takes the one for the start of a query and the other for a
/// `/`): the TypeScript then ends with `Module not found` before its first
/// line, and so must this.
#[cfg(unix)]
fn loadable(package_root: &std::path::Path) -> bool {
    let plain = |path: &std::path::Path| !path.as_os_str().as_encoded_bytes().iter().any(|byte| matches!(byte, b'?' | b'\\'));
    std::fs::canonicalize(package_root).is_ok_and(|real| plain(package_root) && plain(&real))
}

/// On Windows a `\` separates directories and a `?` cannot be in a name.
#[cfg(not(unix))]
fn loadable(_package_root: &std::path::Path) -> bool {
    true
}

/// Whether search.rs reads the command line; the rest is for args.rs.
#[cfg(any(target_os = "linux", target_os = "macos"))]
fn searchable(args: &[String]) -> bool {
    search::parse_args(args).is_some()
}

#[cfg(not(any(target_os = "linux", target_os = "macos")))]
fn searchable(_args: &[String]) -> bool {
    false
}

/// `onenote search <query>`: what it prints, or `HandBack`.
///
/// On Linux and macOS. The last line of a search carries a local time
/// written by `toLocaleString()`, and the rows come from bun:sqlite. On both
/// bun writes the time as en-US whatever the user's language (compared
/// under LANG and LC_ALL, and on macOS also under another language and
/// region in the user's preferences). On macOS bun reads the time zone data
/// of the system's ICU, which macOS updates by itself, and opens the index
/// with the system's SQLite; time.rs and search.rs hand back where those
/// can differ from what is compiled in here (an edition of the data that was
/// not compared, an index without its -wal file). On Windows nothing of the
/// search was compared, so there it stays the JavaScript's, and SQLite is
/// not even compiled in.
#[cfg(any(target_os = "linux", target_os = "macos"))]
fn search(args: &[String]) -> Result<String, HandBack> {
    let args = search::parse_args(args).ok_or(HandBack)?;
    let machine = machine()?;
    search::run(&args, &machine)
}

#[cfg(not(any(target_os = "linux", target_os = "macos")))]
fn search(_args: &[String]) -> Result<String, HandBack> {
    Err(HandBack)
}

/// `onenote auth setup`: the guide, word for word (src/index.ts, the
/// `setup` command under `auth`).
fn auth_setup() -> Result<String, HandBack> {
    machine()?;
    Ok(include_str!("auth_setup.txt").to_string())
}

/// Runs a ported command. It works out everything it will print before
/// printing any of it, so `HandBack` (and a bug that makes it panic) leaves
/// nothing behind and the JavaScript can do the whole invocation
/// (`js_fallback::attempt`). The update notice, when there is one, follows
/// the output on stderr; a command handed back gets it from the JavaScript.
fn answer(command: impl FnOnce() -> Result<String, HandBack>, updates: Option<update_check::Updates>) {
    if let Some(output) = js_fallback::attempt(command) {
        let mut stdout = std::io::stdout().lock();
        // A reader that has gone away (`| head`) is not an error.
        let _ = stdout.write_all(output.as_bytes()).and_then(|()| stdout.flush());
        if let Some(updates) = updates {
            updates.finish();
        }
        std::process::exit(0);
    }
}

/// `answer` for a command that may also fail the way the TypeScript does,
/// with its output on both streams and the exit code.
fn reply(command: impl FnOnce() -> Result<(console::Console, i32), HandBack>, updates: Option<update_check::Updates>) {
    if let Some((mut console, code)) = js_fallback::attempt(command) {
        console.flush();
        if let Some(updates) = updates {
            updates.finish();
        }
        std::process::exit(code);
    }
}

/// Whether `onenote upgrade <args>` is one the JavaScript's `upgrade`
/// command reads the same way: `--check`, and `--to <version>` or
/// `--to=<version>`, each at most once. Anything else (`--help`, an option
/// it does not have) is yargs's to answer.
fn upgrade_args(args: &[String]) -> bool {
    let (mut check, mut to, mut i) = (false, false, 0);
    while let Some(arg) = args.get(i) {
        match arg.as_str() {
            "--check" if !check => check = true,
            "--to" if !to && args.get(i + 1).is_some_and(|value| !value.starts_with('-')) => {
                to = true;
                i += 1;
            }
            arg if !to && arg.starts_with("--to=") => to = true,
            _ => return false,
        }
        i += 1;
    }
    true
}

fn main() {
    // Arguments that are not valid UTF-8 are for the JavaScript to deal with.
    let args: Option<Vec<String>> = std::env::args_os().skip(1).map(|arg| arg.into_string().ok()).collect();
    // Before anything runs: starts the day's update check in the background
    // when it is due, and keeps the notice for after the output. Not for
    // `upgrade`, which checks for itself: its install must not meet one that
    // a background check would start.
    let config = update_check::Config {
        tool: "onenote",
        package: "onenote-cli",
        current: env!("CARGO_PKG_VERSION"),
        root: js_fallback::package_root(),
        level: update_check::Level::Notify,
        interval: update_check::DAY,
    };
    let updates = match &args {
        Some(args) if update_check::is_upgrade(args) => None,
        _ => Some(update_check::start(&config)),
    };
    if let (Some(args), true) = (&args, native()) {
        // Ported commands, one arm each, switched on once their parity cases
        // (rs/parity.json) pass. An arm takes only the invocations it
        // implements exactly; for the rest it returns and the JavaScript runs.
        match args.first().map(String::as_str) {
            // updates.mjs, with node or bun: what the JavaScript's `upgrade` runs.
            Some("upgrade") if upgrade_args(&args[1..]) => std::process::exit(update_check::upgrade(&config, &args[1..])),
            Some("search") if searchable(&args[1..]) => answer(|| search(&args[1..]), updates),
            _ => match args::read(args) {
                args::Line::Help(id) => reply(|| commands::show_help(id, &machine()?), updates),
                args::Line::Version => reply(|| commands::show_version(&machine()?), updates),
                args::Line::Wrong(id, wrong) => reply(|| commands::refuse(id, &wrong, &machine()?), updates),
                args::Line::Run("auth setup", _) => answer(auth_setup, updates),
                args::Line::Run(id, values) => reply(|| commands::run(id, &values, &machine()?), updates),
                args::Line::Yargs => {}
            },
        }
    }
    // The JavaScript would make the change a second time. Nothing gets here
    // after one (`js_fallback::attempt` sees to it); this is the last guard.
    if graph::changed() {
        std::process::exit(101);
    }
    // Nor may it go by a token cache that is out of date (login.rs). A
    // command that cannot go on says so itself (commands.rs); this is for a
    // panic.
    if login::unsaved() {
        eprintln!("Error: {}", login::STOPPED);
        std::process::exit(101);
    }
    js_fallback::run(JS_ENTRY)
}

#[cfg(test)]
mod tests {
    use super::upgrade_args;

    #[test]
    fn upgrade_takes_what_the_javascript_reads_the_same_way() {
        let args = |list: &[&str]| list.iter().map(|arg| arg.to_string()).collect::<Vec<_>>();
        for taken in [&[][..], &["--check"], &["--to", "1.2.3"], &["--to=next"], &["--check", "--to", "latest"], &["--to=", "--check"]] {
            assert!(upgrade_args(&args(taken)), "{taken:?}");
        }
        for yargs in [&["--help"][..], &["-h"], &["--version"], &["--check", "--check"], &["--to"], &["--to", "--check"], &["--to", "1", "--to", "2"], &["now"], &["--check=true"], &["--no-check"]] {
            assert!(!upgrade_args(&args(yargs)), "{yargs:?}");
        }
    }
}
