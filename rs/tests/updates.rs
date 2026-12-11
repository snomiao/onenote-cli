//! The update check (src/update_check.rs and ../updates.mjs; README
//! "Updates") seen from outside: the binary and the TypeScript, each against
//! a registry of the test's own on 127.0.0.1 and a cache directory of its
//! own, with nothing set that turns updates off (`CI` among them).
//!
//! Like the other tests that start the TypeScript, these need bun on PATH and
//! `bun install` done in the repository.
//!
//! Each copy of the package keeps its own state,
//! `<cache>/onenote/update-check-<copy id>.txt`: these tests find it by that
//! pattern, and have updates.mjs name it (`stateFile`) where they write one.

use std::collections::BTreeMap;
use std::ffi::OsStr;
use std::io::{BufRead, BufReader, Write};
use std::net::TcpListener;
use std::path::{Path, PathBuf};
use std::process::{Command, Output};
use std::sync::{Arc, Mutex};
use std::time::{Duration, Instant};

const BINARY: &str = env!("CARGO_BIN_EXE_onenote-cli");
/// The binary's version, as the release pipeline stamps it.
const CURRENT: &str = env!("CARGO_PKG_VERSION");
const GUIDE: &str = include_str!("../src/auth_setup.txt");
const HANDED_BACK: &str = "rustify: handed back to the JavaScript";

fn repo() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).parent().unwrap().to_path_buf()
}

/// The version in the repository's package.json: the TypeScript's.
fn package_version() -> String {
    let text = std::fs::read_to_string(repo().join("package.json")).unwrap();
    let after = &text[text.find("\"version\"").unwrap() + "\"version\"".len()..];
    after.split('"').nth(1).unwrap().to_string()
}

/// An empty directory of the test's own, under the long form of the temp
/// directory. On Windows that may be named with 8.3 short names
/// (`C:\Users\RUNNER~1\...`), which Rust's canonicalize expands and Node's
/// realpath keeps: the binary and updates.mjs would then give the copy two
/// different state files.
fn scratch(name: &str) -> PathBuf {
    let temp = std::fs::canonicalize(std::env::temp_dir()).unwrap();
    let temp = temp.to_str().and_then(|t| t.strip_prefix(r"\\?\")).map(PathBuf::from).unwrap_or(temp);
    let dir = temp.join(format!("onenote-updates-{name}-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).unwrap();
    dir
}

/// A registry that knows onenote-cli: its `latest` is 9.9.9 and every other
/// version is itself. Gives its URL and the paths it was asked for.
fn registry() -> (String, Arc<Mutex<Vec<String>>>) {
    let listener = TcpListener::bind("127.0.0.1:0").unwrap();
    let url = format!("http://{}/", listener.local_addr().unwrap());
    let asked = Arc::new(Mutex::new(Vec::new()));
    let log = asked.clone();
    std::thread::spawn(move || {
        for stream in listener.incoming() {
            let Ok(mut stream) = stream else { continue };
            let mut reader = BufReader::new(stream.try_clone().unwrap());
            let mut request = String::new();
            if reader.read_line(&mut request).is_err() {
                continue;
            }
            // The headers, up to the empty line; a GET has no body.
            loop {
                let mut line = String::new();
                match reader.read_line(&mut line) {
                    Ok(0) | Err(_) => break,
                    Ok(_) if line.trim().is_empty() => break,
                    Ok(_) => {}
                }
            }
            let path = request.split(' ').nth(1).unwrap_or_default().to_string();
            log.lock().unwrap().push(path.clone());
            let (status, body) = match path.strip_prefix("/onenote-cli/") {
                Some(version) => {
                    let version = if version == "latest" { "9.9.9" } else { version };
                    ("200 OK", format!(r#"{{"name":"onenote-cli","version":"{version}"}}"#))
                }
                None => ("404 Not Found", "{}".to_string()),
            };
            let _ = write!(
                stream,
                "HTTP/1.1 {status}\r\ncontent-type: application/json\r\ncontent-length: {}\r\nconnection: close\r\n\r\n{body}",
                body.len()
            );
        }
    });
    (url, asked)
}

/// `program` with the environment the tests run in, less everything that
/// turns updates off or changes how the binary and bun start, and with the
/// test's registry, cache directory and home.
fn command(program: impl AsRef<OsStr>, registry: &str, dir: &Path) -> Command {
    let mut cmd = Command::new(program);
    for (name, _) in std::env::vars_os() {
        let name_upper = name.to_string_lossy().to_ascii_uppercase();
        let off = ["CI", "CONTINUOUS_INTEGRATION", "GITHUB_ACTIONS", "GITLAB_CI", "BUILDKITE", "TF_BUILD", "JENKINS_URL", "NO_UPDATE_NOTIFIER", "SUDO_USER"]
            .contains(&name_upper.as_str())
            || name_upper.starts_with("ONENOTE_");
        let runtime = (name_upper.starts_with("BUN_") && name_upper != "BUN_INSTALL") || name_upper.starts_with("NODE_") || name_upper.starts_with("NPM_CONFIG_");
        if off || runtime || name_upper == "RUSTIFY_HANDBACK_TRACE" {
            cmd.env_remove(&name);
        }
    }
    let home = dir.join("home");
    std::fs::create_dir_all(&home).unwrap();
    cmd.current_dir(&home)
        .env("HOME", &home)
        .env("USERPROFILE", &home)
        .env("npm_config_registry", registry)
        .env("XDG_CACHE_HOME", dir.join("cache"))
        .env("LOCALAPPDATA", dir.join("cache"))
        // Says on stderr when the binary hands a command to the TypeScript.
        .env("RUSTIFY_HANDBACK_TRACE", "1");
    cmd
}

fn run(cmd: &mut Command) -> Output {
    let output = cmd.output().unwrap();
    assert!(!String::from_utf8_lossy(&output.stderr).contains("panicked"), "{output:?}");
    output
}

fn text(bytes: &[u8]) -> String {
    String::from_utf8_lossy(bytes).replace("\r\n", "\n")
}

/// Every file the update check keeps in the test's cache directory: the state
/// of each copy (`update-check-<copy id>.txt`) and its install lock.
fn state_files(dir: &Path) -> Vec<PathBuf> {
    let Ok(entries) = std::fs::read_dir(dir.join("cache").join("onenote")) else {
        return Vec::new();
    };
    entries.map(|entry| entry.unwrap().path()).filter(|path| path.file_name().unwrap().to_string_lossy().starts_with("update-check")).collect()
}

/// The state of the one copy these tests run, as `key=value` lines; none when
/// there is no state yet.
fn state(dir: &Path) -> BTreeMap<String, String> {
    let files: Vec<PathBuf> = state_files(dir).into_iter().filter(|path| path.extension().is_some_and(|ext| ext == "txt")).collect();
    assert!(files.len() <= 1, "one copy, one state: {files:?}");
    let text = files.first().map(|file| std::fs::read_to_string(file).unwrap()).unwrap_or_default();
    text.lines().filter_map(|line| line.split_once('=')).map(|(k, v)| (k.to_string(), v.to_string())).collect()
}

/// A copy of the package at `root`: package.json and updates.mjs, and on
/// Linux and macOS the TypeScript too, with the repository's dependencies, as
/// rs/parity/package.sh gives a parity case its package.
fn package_at(root: &Path) -> PathBuf {
    std::fs::create_dir_all(root).unwrap();
    for file in ["package.json", "updates.mjs"] {
        std::fs::copy(repo().join(file), root.join(file)).unwrap();
    }
    #[cfg(unix)]
    {
        std::fs::create_dir_all(root.join("src")).unwrap();
        for entry in std::fs::read_dir(repo().join("src")).unwrap() {
            let entry = entry.unwrap();
            std::fs::copy(entry.path(), root.join("src").join(entry.file_name())).unwrap();
        }
        std::os::unix::fs::symlink(repo().join("node_modules"), root.join("node_modules")).unwrap();
    }
    root.to_path_buf()
}

/// A copy where bun installs the package globally, under `dir`: what counts
/// as a global install, so updates are on for it.
fn global_install(dir: &Path) -> PathBuf {
    package_at(&dir.join(".bun/install/global/node_modules/onenote-cli"))
}

/// The state of the copy at `root`, with `lines` and a check a moment ago, so
/// no run starts one of its own. updates.mjs names the file (`stateFile`).
#[cfg(unix)]
fn seed(dir: &Path, root: &Path, lines: &str) -> BTreeMap<String, String> {
    let named = Command::new("bun")
        .args(["-e", "const u = await import(process.env.UPDATES); console.log(u.stateFile('onenote', process.env, process.platform, process.env.ROOT))"])
        .env("UPDATES", root.join("updates.mjs"))
        .env("ROOT", root)
        .env("XDG_CACHE_HOME", dir.join("cache"))
        .output()
        .unwrap();
    assert!(named.status.success(), "{named:?}");
    let file = PathBuf::from(String::from_utf8(named.stdout).unwrap().trim());
    assert!(file.starts_with(dir.join("cache").join("onenote")), "{file:?}");
    let now = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).unwrap().as_millis();
    std::fs::create_dir_all(file.parent().unwrap()).unwrap();
    std::fs::write(&file, format!("attempted={now}\nchecked={now}\n{lines}")).unwrap();
    state(dir)
}

#[test]
fn upgrade_check_names_the_newer_version() {
    let dir = scratch("check");
    let (url, asked) = registry();

    // The binary, which hands `upgrade` to updates.mjs itself.
    let native = run(command(BINARY, &url, &dir).args(["upgrade", "--check"]).env("ONENOTE_CLI_PACKAGE_ROOT", repo()));
    assert_eq!(native.status.code(), Some(0), "{native:?}");
    assert!(text(&native.stdout).contains(&format!("onenote 9.9.9 is available (this is {CURRENT}).\n")), "{native:?}");
    assert!(!text(&native.stderr).contains(HANDED_BACK), "{native:?}");
    assert_eq!(*asked.lock().unwrap(), ["/onenote-cli/latest".to_string(), format!("/onenote-cli/{CURRENT}")]);

    // The TypeScript's `upgrade` command.
    asked.lock().unwrap().clear();
    let version = package_version();
    let js = run(command("bun", &url, &dir).arg(repo().join("src/index.ts")).args(["upgrade", "--check"]));
    assert_eq!(js.status.code(), Some(0), "{js:?}");
    assert!(text(&js.stdout).contains(&format!("onenote 9.9.9 is available (this is {version}).\n")), "{js:?}");
    assert_eq!(*asked.lock().unwrap(), ["/onenote-cli/latest".to_string(), format!("/onenote-cli/{version}")]);

    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn in_ci_nothing_is_written_or_printed() {
    let dir = scratch("ci");
    let (url, asked) = registry();
    let root = global_install(&dir);

    let native = run(command(BINARY, &url, &dir).args(["auth", "setup"]).env("ONENOTE_CLI_PACKAGE_ROOT", &root).env("CI", "true"));
    assert_eq!((native.status.code(), text(&native.stdout), text(&native.stderr)), (Some(0), GUIDE.to_string(), String::new()));
    #[cfg(unix)]
    {
        let js = run(command("bun", &url, &dir).arg(root.join("src/index.ts")).args(["auth", "setup"]).env("CI", "true"));
        assert_eq!((js.status.code(), text(&js.stdout), text(&js.stderr)), (Some(0), GUIDE.to_string(), String::new()));
    }
    assert_eq!(state_files(&dir), Vec::<PathBuf>::new(), "no state in CI");
    assert!(asked.lock().unwrap().is_empty(), "no check in CI");

    // Outside CI the same command starts the day's check in the background,
    // and its output stays the same.
    let native = run(command(BINARY, &url, &dir).args(["auth", "setup"]).env("ONENOTE_CLI_PACKAGE_ROOT", &root));
    assert_eq!((native.status.code(), text(&native.stdout), text(&native.stderr)), (Some(0), GUIDE.to_string(), String::new()));
    let start = Instant::now();
    while !state(&dir).contains_key("checked") && start.elapsed() < Duration::from_secs(30) {
        std::thread::sleep(Duration::from_millis(100));
    }
    let found = state(&dir);
    assert_eq!(found.get("latest").map(String::as_str), Some("9.9.9"), "{found:?}");
    assert_eq!(found.get("command").map(String::as_str), Some("bun add -g onenote-cli@latest"), "{found:?}");
    assert_eq!(*asked.lock().unwrap(), ["/onenote-cli/latest".to_string(), format!("/onenote-cli/{CURRENT}")]);

    let _ = std::fs::remove_dir_all(&dir);
}

/// On a terminal (rs/parity/terminal.py, python3's pty): the notice comes
/// after the command's output, once per check, and never in CI.
#[cfg(unix)]
#[test]
fn at_a_terminal_the_notice_follows_the_output_once() {
    let dir = scratch("terminal");
    let (url, asked) = registry();
    let root = global_install(&dir);
    let terminal = concat!(env!("CARGO_MANIFEST_DIR"), "/parity/terminal.py");
    let entry = root.join("src/index.ts");
    let sides: [(&str, Vec<&OsStr>, String); 2] = [
        ("binary", vec![OsStr::new(BINARY)], CURRENT.to_string()),
        ("TypeScript", vec![OsStr::new("bun"), entry.as_os_str()], package_version()),
    ];
    for (side, program, version) in sides {
        let at_a_terminal = |ci: bool| {
            let mut cmd = command("python3", &url, &dir);
            cmd.arg(terminal).args(&program).args(["auth", "setup"]).env("ONENOTE_CLI_PACKAGE_ROOT", &root);
            if ci {
                cmd.env("CI", "true");
            }
            let output = run(&mut cmd);
            assert_eq!(output.status.code(), Some(0), "{side}: {output:?}");
            text(&output.stdout)
        };
        let notice = format!(
            "onenote 9.9.9 is available (this is {version}). Update: bun add -g onenote-cli@latest\n(ONENOTE_UPDATES=off turns these notices off.)\n"
        );

        // A check that found 9.9.9 a moment ago, for a copy bun installed.
        let seeded = seed(&dir, &root, "latest=9.9.9\ncommand=bun add -g onenote-cli@latest\n");
        assert_eq!(at_a_terminal(true), GUIDE, "{side}: nothing in CI");
        assert_eq!(state(&dir), seeded, "{side}: the state is left as it was in CI");

        assert_eq!(at_a_terminal(false), format!("{GUIDE}{notice}"), "{side}: the notice, after the output");
        assert_eq!(state(&dir).get("notified"), seeded.get("checked"), "{side}");
        assert_eq!(at_a_terminal(false), GUIDE, "{side}: once per check");
    }
    assert!(asked.lock().unwrap().is_empty(), "the seeded check was not due again");

    let _ = std::fs::remove_dir_all(&dir);
}

/// `upgrade --help` is the help, from the binary and from the TypeScript:
/// exit 0 and nothing installed, for a copy that `upgrade` does update. The
/// copy is where npm installs it globally (`<prefix>/lib/node_modules`, its
/// commands in `<prefix>/bin`), and the `npm` first on PATH only writes down
/// how it was run.
#[cfg(unix)]
#[test]
fn upgrade_help_exits_0_and_installs_nothing() {
    use std::os::unix::fs::PermissionsExt;
    let dir = scratch("help");
    let (url, _) = registry();
    let prefix = dir.join("npm");
    let root = package_at(&prefix.join("lib/node_modules/onenote-cli"));
    std::fs::create_dir_all(prefix.join("bin")).unwrap();
    for name in ["onenote", "onenote-cli"] {
        std::os::unix::fs::symlink(root.join("src/index.ts"), prefix.join("bin").join(name)).unwrap();
    }
    let fake = dir.join("fake-bin");
    std::fs::create_dir_all(&fake).unwrap();
    let log = dir.join("npm-was-run");
    std::fs::write(fake.join("npm"), format!("#!/bin/sh\necho \"$*\" >> '{}'\n", log.display())).unwrap();
    std::fs::set_permissions(fake.join("npm"), std::fs::Permissions::from_mode(0o755)).unwrap();
    let path = std::env::join_paths(std::iter::once(fake).chain(std::env::split_paths(&std::env::var_os("PATH").unwrap_or_default()))).unwrap();

    let entry = root.join("src/index.ts");
    let sides: [(&str, Vec<&OsStr>); 2] = [("binary", vec![OsStr::new(BINARY)]), ("TypeScript", vec![OsStr::new("bun"), entry.as_os_str()])];
    for (side, program) in sides {
        let _ = std::fs::remove_dir_all(dir.join("cache"));
        let upgrade = |args: &[&str]| {
            let mut cmd = command(program[0], &url, &dir);
            cmd.args(&program[1..]).arg("upgrade").args(args).env("PATH", &path).env("ONENOTE_CLI_PACKAGE_ROOT", &root);
            let output = run(&mut cmd);
            let npm = std::fs::read_to_string(&log).unwrap_or_default();
            let _ = std::fs::remove_file(&log);
            (output, npm)
        };
        let (help, npm) = upgrade(&["--help"]);
        assert_eq!(help.status.code(), Some(0), "{side}: {help:?}");
        assert!(text(&help.stdout).contains("Update onenote-cli with the package manager that installed it"), "{side}: {help:?}");
        assert_eq!(npm, "", "{side}: upgrade --help installs nothing");
        // Nor does `upgrade` start the day's check: no state yet.
        assert_eq!(state_files(&dir), Vec::<PathBuf>::new(), "{side}");

        let (output, npm) = upgrade(&[]);
        assert_eq!(output.status.code(), Some(0), "{side}: {output:?}");
        assert_eq!(npm, "install -g onenote-cli@latest\n", "{side}: without --help the same copy is upgraded");
    }

    let _ = std::fs::remove_dir_all(&dir);
}
