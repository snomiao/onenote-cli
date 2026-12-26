//! The commands of src/index.ts that ask Microsoft Graph: `ls`, the
//! `notebooks`, `sections`, `section-groups` and `pages` commands, `read`,
//! `export`, `rm`, `cp`, `rename`, `open`, `sync` and `search --online`; with
//! them `reindex`, `init`, `auth whoami`, `auth list`, `auth login` and `auth logout`, and
//! yargs's own answers (`--help`, `--version`, a command line that is wrong).
//!
//! args.rs reads the command line, help.rs has what yargs prints. When a
//! command fails, that is the command's help and the error, on stderr.
//!
//! A command that changes something at Microsoft settles beforehand all that
//! could make it hand back: whether it can print an error here, the notebook
//! list it has to write, the token, every item it has to find. `Graph::change`
//! then sends the one request, and from there on everything ends here.

use crate::args::{Values, Wrong};
use crate::console::{self, Console, Errors};
use crate::graph::Fail;
use crate::json::{self, Json};
use crate::markdown::markdown_to_html;
use crate::refs::{normalize_ref, Session};
use crate::render::{encode_uri_component, sha4};
#[cfg(any(target_os = "linux", target_os = "macos"))]
use crate::{cache, progress::Progress, sync};
use crate::{auth, export, help, jsurl, login, online, persist, read, HandBack, Machine};

/// The command's own values, in the names of src/index.ts.
struct Listing {
    json: bool,
    limit: Option<usize>,
}

/// Whether the command prints on stderr even when all goes well, or changes
/// something: then it is started only where stderr can be written here.
fn needs_errors(id: &str) -> bool {
    !matches!(id, "ls" | "notebooks list" | "notebooks get" | "sections list" | "sections get" | "section-groups list" | "pages list" | "pages get" | "auth whoami" | "auth list" | "auth logout" | "init" | "open" | "search" | "reindex")
}

/// Variables that change where fetch connects or whom it trusts: bun reads
/// them, the client here does not.
pub fn network_plain() -> Result<(), HandBack> {
    for (name, value) in std::env::vars_os() {
        let name = name.to_string_lossy().to_ascii_uppercase();
        if matches!(name.as_str(), "HTTP_PROXY" | "HTTPS_PROXY" | "ALL_PROXY" | "SSL_CERT_FILE" | "SSL_CERT_DIR") && !value.is_empty() {
            return Err(HandBack);
        }
    }
    Ok(())
}

/// Variables in a .env file that would count: the client id, a proxy, the
/// home directory, the language.
pub fn dotenv_plain(machine: &Machine) -> Result<(), HandBack> {
    crate::runtime::dotenv_without(&machine.package_root, &[b"ONENOTE", b"PROXY", b"SSL", b"CERT", b"HOME", b"PROFILE", b"LANG", b"LC_", b"YARGS", b"COLOR"])
}

/// The language and the look of an error, where both are known and yargs
/// would wrap its help as it stands here.
pub fn voice() -> Result<(&'static str, Errors), HandBack> {
    if !console::wide() {
        return Err(HandBack);
    }
    Ok((help::language()?, console::errors()?))
}

/// `--help` and `help`.
pub fn show_help(id: &str, machine: &Machine) -> Result<(Console, i32), HandBack> {
    dotenv_plain(machine)?;
    if !console::wide() {
        return Err(HandBack);
    }
    let mut console = Console::new(machine.terminal, None);
    console.log(&help::help(help::language()?, id));
    Ok((console, 0))
}

/// A command line yargs refuses.
pub fn refuse(id: &str, wrong: &Wrong, machine: &Machine) -> Result<(Console, i32), HandBack> {
    dotenv_plain(machine)?;
    let (language, errors) = voice()?;
    let mut console = Console::new(machine.terminal, Some(errors));
    console.error(&help::help(language, id))?;
    console.error(&help::wrong(language, wrong))?;
    Ok((console, 1))
}

/// `--version`: that of the package, from its package.json.
pub fn show_version(machine: &Machine) -> Result<(Console, i32), HandBack> {
    let text = std::fs::read_to_string(machine.package_root.join("package.json")).map_err(|_| HandBack)?;
    let version = match json::parse(&text).map_err(|_| HandBack)? {
        Json::Obj(package) => package.get("version").and_then(Json::as_str).filter(|version| !version.is_empty()).ok_or(HandBack)?.to_string(),
        _ => return Err(HandBack),
    };
    let mut console = Console::new(machine.terminal, None);
    console.log(&version);
    Ok((console, 0))
}

/// Runs a command: what it prints and its exit code, or `HandBack`.
///
/// While the token cache may be out of date the JavaScript must not run
/// (login.rs): then the command ends here, with an error of its own.
pub fn run(id: &'static str, values: &Values, machine: &Machine) -> Result<(Console, i32), HandBack> {
    match work(id, values, machine) {
        Err(HandBack) if login::unsaved() => {
            let mut console = Console::new(machine.terminal, Some(console::errors().unwrap_or(Errors::Plain)));
            console.error(&format!("Error: {}", login::STOPPED))?;
            Ok((console, 1))
        }
        done => done,
    }
}

fn work(id: &'static str, values: &Values, machine: &Machine) -> Result<(Console, i32), HandBack> {
    network_plain()?;
    dotenv_plain(machine)?;
    // Where an error is printed by the binary; elsewhere it goes back.
    let voice = voice();
    if needs_errors(id) {
        voice?;
    }
    let mut session = Session::new(&machine.package_root, voice.is_ok())?;
    let mut console = Console::new(machine.terminal, voice.ok().map(|(_, errors)| errors));
    let code = match answer(id, values, &mut session, &mut console) {
        Ok(()) => 0,
        Err(Fail::HandBack) => return Err(HandBack),
        Err(Fail::Notice(text)) => {
            // One console.error, with its line break in the text.
            console.error(text.strip_suffix('\n').unwrap_or(&text))?;
            1
        }
        Err(fail) => {
            let (language, _) = voice?;
            console.error(&help::help(language, id))?;
            console.error(&format!("\nError: {}", fail.message().ok_or(HandBack)?))?;
            1
        }
    };
    let kept = session.finish();
    if !session.graph.begun() {
        kept?;
    }
    Ok((console, code))
}

/// A value of an item in the answer to a change: `variable.key`, where
/// `variable` is what the TypeScript calls it.
fn answered<'a>(item: &'a Json, variable: &str, key: &str) -> Result<Option<&'a Json>, Fail> {
    item.prop(key).map_err(|_| Fail::Error(format!("null is not an object (evaluating '{variable}.{key}')")))
}

fn name_body(name: &str) -> String {
    json::object([("displayName", json::string(name))]).compact()
}

const JSON_BODY: &str = "application/json";

/// `updatePage(ref, [command])`
fn update_page(reference: &str, command: Json, session: &mut Session) -> Result<(), Fail> {
    let page = session.page(reference)?;
    session.change("PATCH", &format!("{}/onenote/pages/{}/content", page.api_base, page.id), Some((JSON_BODY, &Json::Arr(vec![command]).compact())))?;
    Ok(())
}

fn rename_page(reference: &str, title: &str, session: &mut Session) -> Result<(), Fail> {
    update_page(reference, json::object([("target", json::string("title")), ("action", json::string("replace")), ("content", json::string(title))]), session)
}

/// `renameNotebook(ref, name)`: the new name, as the answer has it.
fn rename_notebook(reference: &str, name: &str, session: &mut Session) -> Result<Option<Json>, Fail> {
    let notebook = session.notebook(reference)?;
    let shown = read::text_or(notebook.name.as_ref(), "")?;
    if let (Some(site_id), false) = (notebook.api_base.strip_prefix("/sites/"), shown.is_empty()) {
        // The notebook's folder is renamed.
        let item = session.graph.get(&format!("/sites/{site_id}/drive/root:/Notebooks/{}:", encode_uri_component(&shown)))?;
        let id = match item.prop("id").map_err(|_| HandBack)? {
            Some(Json::Str(id)) if !id.is_empty() => id.clone(),
            Some(id) if id.truthy() => return Err(Fail::HandBack),
            _ => return Err(Fail::Error(format!("Could not find DriveItem for notebook '{shown}'."))),
        };
        session.change("PATCH", &format!("/sites/{site_id}/drive/items/{id}"), Some((JSON_BODY, &json::object([("name", json::string(name))]).compact())))?;
        return Ok(Some(json::string(name)));
    }
    let answer = session.change("PATCH", &format!("{}/onenote/notebooks/{}", notebook.api_base, notebook.id), Some((JSON_BODY, &name_body(name))))?.json()?;
    Ok(answered(&answer, "nb", "displayName")?.cloned())
}

/// `renameSection(ref, name)`; `variable`: see `answered`.
fn rename_section(reference: &str, name: &str, variable: &str, session: &mut Session) -> Result<Option<Json>, Fail> {
    let section = session.section(reference)?;
    let answer = session.change("PATCH", &format!("{}/onenote/sections/{}", section.api_base, section.id), Some((JSON_BODY, &name_body(name))))?.json()?;
    Ok(answered(&answer, variable, "displayName")?.cloned())
}

/// `confirmPageSha(ref, sha, verb)`: whether the page is the one the user
/// has seen. Without a sha it is shown, and nothing is changed.
fn confirm(reference: &str, sha: Option<&str>, verb: &str, session: &mut Session, console: &mut Console) -> Result<bool, Fail> {
    let page = read::read(reference, false, session)?;
    let html = match page.html.as_deref() {
        Some(html) if page.page && !html.is_empty() => html,
        _ => return Err(Fail::Error(format!("'{reference}' is not a page \u{2014} {verb} only operates on pages."))),
    };
    let now = sha4(html);
    let Some(sha) = sha.filter(|sha| !sha.is_empty()) else {
        console.heading(&page.title, page.breadcrumb.as_deref());
        console.log(&page.content);
        console.error("")?;
        console.error(&console.yellow(&format!("Dry run. To {verb}, re-run with --sha={now}")))?;
        return Ok(false);
    };
    if sha != now {
        return Err(Fail::Error(format!("sha mismatch: expected '{now}', got '{sha}'. Re-read the page \u{2014} content may have changed.")));
    }
    Ok(true)
}

/// `renderHtmlContent(content, md)`
fn html_content(content: &str, md: bool) -> String {
    if md {
        markdown_to_html(content)
    } else {
        content.to_string()
    }
}

fn answer(id: &str, values: &Values, session: &mut Session, console: &mut Console) -> Result<(), Fail> {
    let text = |name: &str| values.text(name).unwrap_or("");
    let reference = normalize_ref(text("ref"));
    // `argv.ref ?? argv.notebook`, normalized.
    let within = |other: &str| values.text("ref").or(values.text(other)).map(normalize_ref);
    let listing = Listing { json: values.flag("json"), limit: values.number("limit") };
    let terminal = console.terminal;
    match id {
        "ls" => {
            let path = values.text("path").map(normalize_ref);
            let segments = path.map_or(0, |path| path.split('/').filter(|s| !s.is_empty()).count());
            let (items, kind) = match segments {
                0 => (session.notebooks()?, "notebook"),
                1 => (session.sections(path)?, "section"),
                2 => (session.pages(path)?, "page"),
                _ => {
                    let path = path.unwrap_or_default();
                    return Err(Fail::Error(format!("Path '{path}' points to a page, not a listable container. Use 'onenote read {path}' to view it.")));
                }
            };
            console.out(print_list(&items.unwrap_or_default(), Some(kind), terminal)?);
        }
        "notebooks list" => console.out(output_list(session.notebooks()?, &listing, Some("notebook"), terminal)?),
        "sections list" => console.out(output_list(session.sections(within("notebook"))?, &listing, Some("section"), terminal)?),
        "section-groups list" => console.out(output_list(session.section_groups(within("notebook"))?, &listing, None, terminal)?),
        "pages list" => console.out(output_list(session.pages(within("section"))?, &listing, Some("page"), terminal)?),
        "notebooks get" => console.log(&session.get_notebook(reference)?.pretty()),
        "sections get" => console.log(&session.get_section(reference)?.pretty()),
        "pages get" => console.log(&session.get_page(reference)?.pretty()),
        "pages content" => {
            // A sign-in may have to show its message in between.
            login::say_first(&console.dim("[deprecated] Use 'onenote read <ref> --html' instead."));
            let content = session.page(reference).and_then(|page| session.graph.text(&format!("{}/onenote/pages/{}/content", page.api_base, page.id)));
            if let Some(deprecated) = login::take_first() {
                console.error(&deprecated)?;
            }
            console.log(&content?);
        }
        "read" => {
            let raw = values.flag("html");
            let found = read::read(normalize_ref(text("url")), !raw, session)?;
            let html = found.html.as_deref().filter(|html| !html.is_empty());
            match html {
                Some(html) if raw => console.log(html),
                _ => {
                    console.heading(&found.title, found.breadcrumb.as_deref());
                    console.log(&found.content);
                }
            }
            if let (true, Some(html)) = (found.page, html) {
                console.error(&console.dim(&format!("sha: {}", sha4(html))))?;
            }
        }
        "export" => export::run(reference, text("output"), values.text("assets-dir"), values.text("format"), session, console)?,
        "notebooks create" => {
            let answer = session.change("POST", "/me/onenote/notebooks", Some((JSON_BODY, &name_body(text("name")))))?.json()?;
            console.log_value("Created notebook:", answered(&answer, "nb", "displayName")?);
            console.log_value("ID:", answered(&answer, "nb", "id")?);
        }
        "sections create" => {
            let notebook = session.notebook(normalize_ref(text("notebook")))?;
            let path = format!("{}/onenote/notebooks/{}/sections", notebook.api_base, notebook.id);
            let answer = session.change("POST", &path, Some((JSON_BODY, &name_body(text("name")))))?.json()?;
            console.log_value("Created section:", answered(&answer, "section", "displayName")?);
            console.log_value("ID:", answered(&answer, "section", "id")?);
        }
        "pages create" => {
            let body = text("body");
            let body = if json::js_trim(body).is_empty() { "<p></p>".to_string() } else { html_content(body, values.flag("md")) };
            let section = session.section(normalize_ref(text("section")))?;
            let page = format!("\n<!DOCTYPE html>\n<html>\n  <head>\n    <title>{}</title>\n  </head>\n  <body>\n    {body}\n  </body>\n</html>", text("title"));
            let answer = session.change("POST", &format!("{}/onenote/sections/{}/pages", section.api_base, section.id), Some(("text/html", &page)))?.json()?;
            console.log_value("Created page:", answered(&answer, "page", "title")?);
            console.log_value("ID:", answered(&answer, "page", "id")?);
        }
        "notebooks rename" => console.log_value("Notebook renamed to:", rename_notebook(reference, text("name"), session)?.as_ref()),
        "sections rename" => console.log_value("Section renamed to:", rename_section(reference, text("name"), "section", session)?.as_ref()),
        "pages rename" => {
            rename_page(reference, text("title"), session)?;
            console.log(&format!("Page renamed to: {}", text("title")));
        }
        "rename" => {
            let segments = reference.split('/').filter(|s| !s.is_empty()).count();
            let graph_id = {
                let b = reference.as_bytes();
                b.len() >= 12 && b[0].is_ascii_digit() && b[1] == b'-' && b[2..].iter().all(|b| b.is_ascii_hexdigit() || *b == b'-')
            };
            let name = text("name");
            if reference.contains("://") || graph_id {
                return Err(Fail::Error("rename with a raw ID/URL is ambiguous. Use 'notebooks rename', 'sections rename', or 'pages rename' instead.".into()));
            }
            match segments {
                1 => console.log_value("Notebook renamed to:", rename_notebook(reference, name, session)?.as_ref()),
                2 => console.log_value("Section renamed to:", rename_section(reference, name, "sec", session)?.as_ref()),
                _ => {
                    rename_page(reference, name, session)?;
                    console.log(&format!("Page renamed to: {name}"));
                }
            }
        }
        "pages append" => {
            let content = html_content(text("content"), values.flag("md"));
            update_page(reference, json::object([("target", json::string("body")), ("action", json::string("append")), ("content", json::string(&content))]), session)?;
            console.log("Appended to page.");
        }
        "pages update" => {
            if text("action") == "replace" && !confirm(reference, values.text("sha"), "replace", session, console)? {
                return Ok(());
            }
            let content = html_content(text("content"), values.flag("md"));
            let mut command = json::Object::new();
            command.set("target", json::string(text("target")));
            command.set("action", json::string(text("action")));
            command.set("content", json::string(&content));
            if !text("position").is_empty() {
                command.set("position", json::string(text("position")));
            }
            update_page(reference, Json::Obj(command), session)?;
            console.log(&console.green("Page updated."));
        }
        "rm" | "pages delete" => {
            if !confirm(reference, values.text("sha"), "delete", session, console)? {
                return Ok(());
            }
            let page = session.page(reference)?;
            session.change("DELETE", &format!("{}/onenote/pages/{}", page.api_base, page.id), None)?;
            console.log(&console.green("Page deleted."));
        }
        "cp" => copy(normalize_ref(text("src")), normalize_ref(text("dst")), session, console)?,
        "open" => online::open(reference, session, console)?,
        // The search in the index is search.rs's.
        "search" if values.flag("online") => online::search(text("query"), session, console)?,
        "auth whoami" | "auth list" | "init" => {
            let whoami = id != "auth list";
            if id == "init" {
                session.graph.sign_in()?;
            }
            let client = match auth::config()? {
                auth::Config::Placeholder => return Err(Fail::Notice(auth::notice()?)),
                auth::Config::Client(client) => client,
            };
            let cache = auth::Cache::read(&client)?;
            let accounts = cache.accounts();
            if accounts.is_empty() {
                console.log(if whoami { "Not logged in. Run `onenote auth login` to authenticate." } else { "No accounts logged in. Run `onenote auth login` to authenticate." });
            }
            for account in accounts {
                console.log(&format!("{}  ({})", account.username, account.name.as_deref().unwrap_or("")));
                if whoami {
                    console.log(&format!("  tenant: {}  env: {}", account.tenant_id, account.environment));
                }
            }
            if id == "init" {
                console.log(&console.green("\nReady. Try: onenote ls"));
            }
        }
        "auth login" => login::sign_in(console)?,
        "auth logout" => logout(values.text("email"), values.flag("all"), console)?,
        #[cfg(any(target_os = "linux", target_os = "macos"))]
        "sync" => {
            let value = |name: &str| values.text(name).map(str::to_string);
            let filter = sync::Filter { account: value("account"), notebook: value("notebook"), section: value("section") };
            let places = cache::places(session.package_root())?;
            let plan = sync::prepare(&places, &filter)?;
            crate::js_fallback::commit();
            let failures = sync::run(&plan, &session.graph, &places, &filter, &mut Progress::new(terminal));
            if !failures.is_empty() {
                for sync::Failure { account, message } in failures {
                    console.error(&format!("Sync failed for {account}: {message}"))?;
                }
                console.flush();
                std::process::exit(1);
            }
        }
        #[cfg(any(target_os = "linux", target_os = "macos"))]
        "reindex" => console.out(cache::reindex(&cache::places(session.package_root())?)?),
        // A search that search.rs has not taken; on Windows also `sync` and
        // `reindex`, which write the index that is not compared there.
        _ => return Err(Fail::HandBack),
    }
    Ok(())
}

/// `logout(email)` and `logoutAll()`. The cache is written as login.rs
/// writes it, under the same lock, so that a command that refreshes a token
/// at the same moment does not bring an account back. If the lock is not free
/// in a few seconds (that command may have been stopped with Ctrl-Z), it is
/// left to the JavaScript, which takes none. The other command reads the file
/// again before it writes, and finds the account gone.
fn logout(email: Option<&str>, all: bool, console: &mut Console) -> Result<(), Fail> {
    let path = auth::cache_path()?;
    if all {
        console.log(if persist::discard(&path) { "Logged out all accounts. Token cache removed." } else { "Already logged out (no cached tokens)." });
        return Ok(());
    }
    let client = match auth::config()? {
        auth::Config::Placeholder => return Err(Fail::Notice(auth::notice()?)),
        auth::Config::Client(client) => client,
    };
    // A new file that a killed command left may have an account's tokens in
    // it: the one who takes the lock puts them where they belong, or removes
    // them.
    if persist::leftover(&path) {
        drop(persist::Keeper::open(&path, LOGOUT_PATIENCE, None)?);
    }
    let mut cache = auth::Cache::read(&client)?;
    let email = match (email.filter(|email| !email.is_empty()), cache.accounts()) {
        (Some(email), _) => email.to_string(),
        (None, []) => {
            console.log("Already logged out (no cached tokens).");
            return Ok(());
        }
        (None, [account]) => account.username.clone(),
        (None, accounts) => {
            console.log("Multiple accounts found. Specify one or use --all:");
            for account in accounts {
                console.log(&format!("  {}", account.username));
            }
            console.log("\nExample: onenote auth logout snomiao@snomiao.com");
            console.log("         onenote auth logout --all");
            return Ok(());
        }
    };
    let wanted = auth::lower(&email)?;
    let find = |cache: &auth::Cache| -> Result<Option<usize>, HandBack> {
        for (at, account) in cache.accounts().iter().enumerate() {
            if auth::lower(&account.username)? == wanted {
                return Ok(Some(at));
            }
        }
        Ok(None)
    };
    if find(&cache)?.is_some() {
        let mut keeper = persist::Keeper::open(&path, LOGOUT_PATIENCE, None)?;
        keeper.prepare()?;
        let mut username = String::new();
        let removed = keeper.settle(|| {
            let elsewhere = |_| "for the JavaScript".to_string();
            cache = auth::Cache::read(&client).map_err(elsewhere)?;
            let Some(at) = find(&cache).map_err(elsewhere)? else { return Ok(None) };
            username = cache.accounts()[at].username.clone();
            let mut without = cache.clone();
            without.remove(at);
            Ok(Some(without.to_text()))
        });
        if removed.map_err(|_| HandBack)? {
            persist::keep_file(&path);
            console.log(&format!("Logged out {username}."));
            return Ok(());
        }
    }
    console.log(&format!("Account '{email}' not found. Logged-in accounts:"));
    for account in cache.accounts() {
        console.log(&format!("  {}", account.username));
    }
    Ok(())
}

/// How long `auth logout` waits for a command that refreshes the sign-in.
const LOGOUT_PATIENCE: std::time::Duration = std::time::Duration::from_secs(5);

/// How long the TypeScript waits for a copy, and between two questions.
const COPY_TIMEOUT: std::time::Duration = std::time::Duration::from_secs(300);
const COPY_POLL: std::time::Duration = std::time::Duration::from_secs(2);

/// `onenote cp`: Graph copies in the background, and is asked how it goes.
/// What it says is printed as it comes.
fn copy(src: &str, dst: &str, session: &mut Session, console: &mut Console) -> Result<(), Fail> {
    let from = session.section(src)?;
    let to = session.notebook(dst)?;
    if from.api_base != to.api_base {
        return Err(Fail::Error(format!("Cross-site section copy is not supported by Graph (source={}, dest={}).", from.api_base, to.api_base)));
    }
    let body = json::object([("id", json::string(&to.id))]).compact();
    let operation = session.change("POST", &format!("{}/onenote/sections/{}/copyToNotebook", from.api_base, from.id), Some((JSON_BODY, &body)))?.operation;
    console.live();
    console.log(&console.dim(&format!("Operation: {operation}")));
    let started = std::time::Instant::now();
    while started.elapsed() < COPY_TIMEOUT {
        let data = session.graph.poll(&operation)?;
        let shown = |value: Option<&Json>| value.map_or("undefined".to_string(), Json::to_text);
        let status = answered(&data, "data", "status")?;
        console.log(&console.dim(&format!("  status: {}", shown(status))));
        match status.and_then(Json::as_str) {
            Some("failed") => {
                let error = data.prop("error").ok().flatten();
                return Err(Fail::Error(format!("Copy failed: {}", error.map_or("undefined".to_string(), Json::compact))));
            }
            Some("completed") => {
                console.log(&console.green("Copy completed."));
                if let Some(place) = data.prop("resourceLocation").ok().flatten().filter(|place| place.truthy()) {
                    console.log(&format!("New section: {}", place.to_text()));
                }
                console.log(&console.dim("Source section was NOT deleted. Verify the copy, then 'onenote rm' the source manually if desired."));
                return Ok(());
            }
            _ => std::thread::sleep(COPY_POLL),
        }
    }
    Err(Fail::Error(format!("Operation did not complete within 300000ms: {operation}")))
}

/// `outputList(items ?? [], argv, type)`
fn output_list(items: Option<Vec<Json>>, listing: &Listing, kind: Option<&str>, terminal: bool) -> Result<String, Fail> {
    let mut items = items.unwrap_or_default();
    if let Some(limit) = listing.limit {
        items.truncate(limit);
    }
    if listing.json {
        return Ok(format!("{}\n", Json::Arr(items).pretty()));
    }
    Ok(print_list(&items, kind, terminal)?)
}

/// `printList(items.map((r) => toListItem(r, type)))`
fn print_list(items: &[Json], kind: Option<&str>, terminal: bool) -> Result<String, HandBack> {
    if items.is_empty() {
        return Ok("No results found.\n".into());
    }
    let dim = |text: &str| if terminal { format!("\x1b[2m{text}\x1b[0m") } else { text.to_string() };
    let mut out = String::new();
    for raw in items {
        let (name, url, subtitle) = list_item(raw, kind, &dim)?;
        let main = match url.filter(|url| !url.is_empty()) {
            None => name,
            Some(url) if terminal => format!("\x1b]8;;{url}\x1b\\{name}\x1b]8;;\x1b\\"),
            Some(url) => format!("[{name}]({url})"),
        };
        let sub = subtitle.map(|subtitle| format!(" {}", dim(&subtitle))).unwrap_or_default();
        out.push_str(&format!("- {main}{sub}\n"));
    }
    Ok(out)
}

/// `raw?.a?.b?.c`, where a missing value and null are both `None`.
fn path<'a>(raw: &'a Json, keys: &[&str]) -> Option<&'a Json> {
    let mut at = raw;
    for key in keys {
        at = at.prop_nullish(key).ok().flatten()?;
    }
    Some(at)
}

/// A value in a template literal, for the values that have a plain form.
fn text_of(value: &Json) -> Result<String, HandBack> {
    value.to_js_string().ok_or(HandBack)
}

/// `toListItem(raw, type)`: the name (with the type after it), the address
/// and the line under it.
fn list_item(raw: &Json, kind: Option<&str>, dim: &dyn Fn(&str) -> String) -> Result<(String, Option<String>, Option<String>), HandBack> {
    let url = path(raw, &["links", "oneNoteWebUrl", "href"]).or_else(|| path(raw, &["links", "oneNoteClientUrl", "href"])).or_else(|| path(raw, &["webUrl"]));
    // Only an address that is text is printed the TypeScript's way here.
    let url = match url {
        None => None,
        Some(Json::Str(url)) => Some(url.clone()),
        Some(_) => return Err(HandBack),
    };
    let name = match path(raw, &["displayName"]).or_else(|| path(raw, &["title"])) {
        None => "(untitled)".to_string(),
        Some(name) => text_of(name)?,
    };
    let date = match path(raw, &["lastModifiedDateTime"]).or_else(|| path(raw, &["createdDateTime"])) {
        Some(date) if date.truthy() => Some(json::js_prefix(&text_of(date)?, 10).ok_or(HandBack)?.to_string()),
        _ => None,
    };
    let suffix = kind.map(|kind| dim(&format!(" .{kind}"))).unwrap_or_default();
    let mut hint = None;
    if let (Some("notebook"), Some(url)) = (kind, url.as_deref().filter(|url| !url.is_empty())) {
        hint = location_hint(url)?;
    }
    let parts: Vec<String> = [hint, date].into_iter().flatten().collect();
    Ok((format!("{name}{suffix}"), url, (!parts.is_empty()).then(|| parts.join("  "))))
}

/// Where a notebook is kept, when that is not the usual
/// `Documents/Notebooks/<name>`: the folder above it.
fn location_hint(url: &str) -> Result<Option<String>, HandBack> {
    let pathname = match jsurl::parse_page_address(url) {
        jsurl::Parsed::Url(address) => address.path,
        // `new URL` throws, and it is caught.
        jsurl::Parsed::Invalid => return Ok(None),
        jsurl::Parsed::Unsure => return Err(HandBack),
    };
    let trimmed = pathname.strip_suffix('/').unwrap_or(&pathname);
    let Some(decoded) = jsurl::decode_uri_component(trimmed) else { return Ok(None) };
    // .replace(/^\/[^/]+\/[^/]+\/Documents\//, "")
    let after = decoded
        .strip_prefix('/')
        .and_then(|rest| rest.split_once('/'))
        .filter(|(first, _)| !first.is_empty())
        .and_then(|(_, rest)| rest.split_once('/'))
        .filter(|(second, _)| !second.is_empty())
        .and_then(|(_, rest)| rest.strip_prefix("Documents/"))
        .unwrap_or(&decoded);
    let segments: Vec<&str> = after.split('/').collect();
    if segments[0] == "Notebooks" {
        return Ok(None);
    }
    let parent = segments[..segments.len() - 1].join("/");
    Ok(Some(if parent.is_empty() { "Documents/".to_string() } else { format!("{parent}/") }))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn location_hints_as_to_list_item_makes_them() {
        let hint = |url: &str| location_hint(url).unwrap();
        assert_eq!(hint("https://contoso-my.sharepoint.com/personal/alice/Documents/Notebooks/Work"), None);
        assert_eq!(hint("https://contoso-my.sharepoint.com/personal/alice/Documents/Shared/Team%20Notes/"), Some("Shared/".into()));
        assert_eq!(hint("https://contoso-my.sharepoint.com/personal/alice/Documents/Work"), Some("Documents/".into()));
        assert_eq!(hint("https://onedrive.live.com/redir.aspx?cid=1"), Some("Documents/".into()));
        assert_eq!(hint("https://h.example/a/b/c"), Some("/a/b/".into()));
        assert_eq!(hint("https://h.example/a%zz/b"), None);
        assert_eq!(hint("https://"), None);
        // `new URL` would throw; not taken apart here.
        assert!(location_hint("not a url").is_err());
    }
}
