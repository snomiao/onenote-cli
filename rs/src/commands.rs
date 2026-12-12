//! The read-only commands of src/index.ts: `ls`, `notebooks list|get`,
//! `sections list|get`, `section-groups list`, `pages list|get`, `auth
//! whoami` and `auth list`.
//!
//! A command line is taken only in the spellings yargs reads one way: the
//! command's own options, each once, with a value that is plainly a value.
//! Anything else (`--help`, an option yargs does not know, a number where a
//! name goes, which yargs turns into a number) is left to yargs.
//!
//! When a command fails, yargs prints the command's help and the error on
//! stderr. The help is the TypeScript's own (rs/src/help/, written by
//! rs/help.gen.mjs from `--help`); it is in English and 80 columns wide only
//! when no terminal is attached and no language is asked for, so a failure
//! anywhere else is left to the JavaScript, which asks Graph again.

use crate::graph::Fail;
use crate::json::{self, Json};
use crate::refs::{normalize_ref, Session};
use crate::{auth, jsurl, HandBack, Machine};

#[derive(Debug, PartialEq)]
pub enum Command {
    /// `ls [path]` and `list [path]`
    Ls(Option<String>),
    NotebooksList(Listing),
    NotebooksGet(String),
    SectionsList(Option<String>, Listing),
    SectionsGet(String),
    SectionGroupsList(Option<String>, Listing),
    PagesList(Option<String>, Listing),
    PagesGet(String),
    Whoami,
    Accounts,
}

/// `--json` and `--limit`.
#[derive(Debug, Default, PartialEq)]
pub struct Listing {
    json: bool,
    limit: Option<usize>,
}

/// What a command prints, and its exit code.
pub struct Output {
    pub stdout: String,
    pub stderr: String,
    pub code: i32,
}

/// The help yargs prints with an error, for each command.
fn help(command: &Command) -> &'static str {
    match command {
        Command::Ls(_) => include_str!("help/ls.txt"),
        Command::NotebooksList(_) => include_str!("help/notebooks-list.txt"),
        Command::NotebooksGet(_) => include_str!("help/notebooks-get.txt"),
        Command::SectionsList(..) => include_str!("help/sections-list.txt"),
        Command::SectionsGet(_) => include_str!("help/sections-get.txt"),
        Command::SectionGroupsList(..) => include_str!("help/section-groups-list.txt"),
        Command::PagesList(..) => include_str!("help/pages-list.txt"),
        Command::PagesGet(_) => include_str!("help/pages-get.txt"),
        // Neither throws anything that gets here.
        Command::Whoami | Command::Accounts => "",
    }
}

/// yargs-parser's `isNumber`: a word it turns into a number.
fn numeric(word: &str) -> bool {
    let lower = word.to_ascii_lowercase();
    if lower.len() > 2 && lower.starts_with("0x") && lower[2..].bytes().all(|b| b.is_ascii_hexdigit()) {
        return true;
    }
    if word.len() > 1 && word.starts_with('0') && word.as_bytes()[1] != b'.' {
        return false;
    }
    // /^[-]?(?:\d+(?:\.\d*)?|\.\d+)(e[-+]?\d+)?$/
    let b = word.strip_prefix('-').unwrap_or(word).as_bytes();
    let digits = |at: usize| b[at.min(b.len())..].iter().take_while(|b| b.is_ascii_digit()).count();
    let mut at = digits(0);
    if at > 0 {
        if b.get(at) == Some(&b'.') {
            at += 1 + digits(at + 1);
        }
    } else if b.first() == Some(&b'.') && digits(1) > 0 {
        at = 1 + digits(1);
    } else {
        return false;
    }
    if b.get(at) == Some(&b'e') {
        let mut next = at + 1;
        if matches!(b.get(next), Some(b'-' | b'+')) {
            next += 1;
        }
        let exponent = digits(next);
        if exponent == 0 {
            return false;
        }
        at = next + exponent;
    }
    at == b.len()
}

/// A word yargs gives to the program as it is.
fn plain(word: &str) -> bool {
    !word.is_empty() && !word.starts_with('-') && !numeric(word) && !matches!(word, "help" | "true" | "false")
}

/// The options a command takes besides `--json` and `--limit`.
#[derive(Clone, Copy, PartialEq)]
enum Filter {
    None,
    /// `--notebook`, `--notebook-id`, `-n`
    Notebook,
    /// `--section`, `--section-id`, `-s`
    Section,
}

/// The words after the command: at most `positionals` of them, and the
/// options it has. `None` for anything else.
fn read_words(words: &[String], positionals: usize, listing: bool, filter: Filter) -> Option<(Vec<String>, Listing, Option<String>)> {
    let mut found = Vec::new();
    let mut out = Listing::default();
    let mut filtered = None;
    let mut i = 0;
    while i < words.len() {
        let word = words[i].as_str();
        // `--name=value`; a short option is taken only as `-n value`.
        let (name, attached) = match word.split_once('=') {
            Some((name, value)) if name.starts_with("--") => (name, Some(value)),
            _ => (word, None),
        };
        let mut value = || -> Option<String> {
            match attached {
                Some(value) => Some(value.to_string()),
                None => {
                    i += 1;
                    words.get(i).cloned()
                }
            }
        };
        match name {
            "--json" if listing && attached.is_none() && !out.json => {
                // A boolean takes a `true` or `false` after it.
                if words.get(i + 1).is_some_and(|next| next == "true" || next == "false") {
                    return None;
                }
                out.json = true;
            }
            "--limit" if listing && out.limit.is_none() => {
                let limit = value()?;
                if limit.is_empty() || limit.len() > 9 || !limit.bytes().all(|b| b.is_ascii_digit()) || (limit.len() > 1 && limit.starts_with('0')) {
                    return None;
                }
                out.limit = Some(limit.parse().ok()?);
            }
            "--notebook" | "--notebook-id" | "-n" if filter == Filter::Notebook && filtered.is_none() => {
                filtered = Some(value().filter(|value| plain(value))?);
            }
            "--section" | "--section-id" | "-s" if filter == Filter::Section && filtered.is_none() => {
                filtered = Some(value().filter(|value| plain(value))?);
            }
            _ if plain(word) && found.len() < positionals => found.push(word.to_string()),
            _ => return None,
        }
        i += 1;
    }
    Some((found, out, filtered))
}

/// The command, when the words are ones this takes.
pub fn parse(args: &[String]) -> Option<Command> {
    let words = |from: usize| &args[from.min(args.len())..];
    let one = |list: Vec<String>| list.into_iter().next();
    match (args.first()?.as_str(), args.get(1).map(String::as_str)) {
        ("ls" | "list", _) => {
            let (found, _, _) = read_words(words(1), 1, false, Filter::None)?;
            Some(Command::Ls(one(found)))
        }
        ("notebooks", Some("list" | "ls")) => {
            let (_, listing, _) = read_words(words(2), 0, true, Filter::None)?;
            Some(Command::NotebooksList(listing))
        }
        ("sections", Some("list" | "ls")) => {
            let (found, listing, filtered) = read_words(words(2), 1, true, Filter::Notebook)?;
            Some(Command::SectionsList(one(found).or(filtered), listing))
        }
        ("section-groups", Some("list" | "ls")) => {
            let (found, listing, filtered) = read_words(words(2), 1, true, Filter::Notebook)?;
            Some(Command::SectionGroupsList(one(found).or(filtered), listing))
        }
        ("pages", Some("list" | "ls")) => {
            let (found, listing, filtered) = read_words(words(2), 1, true, Filter::Section)?;
            Some(Command::PagesList(one(found).or(filtered), listing))
        }
        (kind @ ("notebooks" | "sections" | "pages"), Some("get")) => {
            let (found, _, _) = read_words(words(2), 1, false, Filter::None)?;
            let reference = one(found)?;
            Some(match kind {
                "notebooks" => Command::NotebooksGet(reference),
                "sections" => Command::SectionsGet(reference),
                _ => Command::PagesGet(reference),
            })
        }
        ("auth", Some("whoami")) if args.len() == 2 => Some(Command::Whoami),
        ("auth", Some("list" | "ls")) if args.len() == 2 => Some(Command::Accounts),
        _ => None,
    }
}

/// Whether yargs would print its help in English, as rs/src/help/ has it:
/// no language asked for in the variables it reads.
fn english() -> bool {
    ["LC_ALL", "LC_MESSAGES", "LANG", "LANGUAGE"].iter().all(|name| match std::env::var(name) {
        Err(std::env::VarError::NotPresent) => true,
        Err(std::env::VarError::NotUnicode(_)) => false,
        Ok(value) => value.is_empty() || value == "C" || value == "POSIX" || value.starts_with("C.") || value.starts_with("en_") || value == "en" || value.starts_with("en."),
    })
}

/// Variables that change where fetch connects or whom it trusts: bun reads
/// them, the client here does not.
fn network_plain() -> Result<(), HandBack> {
    for (name, value) in std::env::vars_os() {
        let name = name.to_string_lossy().to_ascii_uppercase();
        if matches!(name.as_str(), "HTTP_PROXY" | "HTTPS_PROXY" | "ALL_PROXY" | "SSL_CERT_FILE" | "SSL_CERT_DIR") && !value.is_empty() {
            return Err(HandBack);
        }
    }
    Ok(())
}

/// Runs the command: what it prints, or `HandBack`.
pub fn run(command: &Command, machine: &Machine) -> Result<Output, HandBack> {
    network_plain()?;
    // A .env file bun or src/auth.ts loads could set the client id, a
    // proxy, the home directory or the language.
    crate::runtime::dotenv_without(&machine.package_root, &[b"ONENOTE", b"PROXY", b"SSL", b"CERT", b"HOME", b"PROFILE", b"LANG", b"LC_"])?;
    let stderr_terminal = std::io::IsTerminal::is_terminal(&std::io::stderr());
    // Where an error is printed by the binary; elsewhere it goes back.
    let errors_here = !machine.terminal && !stderr_terminal && english();
    let mut session = Session::new(&machine.package_root, errors_here)?;
    let outcome = answer(command, &mut session, machine.terminal);
    let output = match outcome {
        Ok(stdout) => Output { stdout, stderr: String::new(), code: 0 },
        Err(Fail::HandBack) => return Err(HandBack),
        Err(Fail::Notice(text)) => {
            if stderr_terminal {
                return Err(HandBack);
            }
            Output { stdout: String::new(), stderr: text, code: 1 }
        }
        Err(fail) => {
            let message = fail.message().ok_or(HandBack)?;
            let help = help(command);
            if !errors_here || help.is_empty() {
                return Err(HandBack);
            }
            Output { stdout: String::new(), stderr: format!("{help}\nError: {message}\n"), code: 1 }
        }
    };
    session.finish()?;
    Ok(output)
}

fn answer(command: &Command, session: &mut Session, terminal: bool) -> Result<String, Fail> {
    let reference = |text: &Option<String>| text.as_deref().map(normalize_ref).map(str::to_string);
    match command {
        Command::Ls(path) => {
            let path = reference(path);
            let segments = path.as_deref().map(|path| path.split('/').filter(|s| !s.is_empty()).count()).unwrap_or(0);
            let (items, kind) = match segments {
                0 => (session.notebooks()?, "notebook"),
                1 => (session.sections(path.as_deref())?, "section"),
                2 => (session.pages(path.as_deref())?, "page"),
                _ => {
                    let path = path.unwrap_or_default();
                    return Err(Fail::Error(format!("Path '{path}' points to a page, not a listable container. Use 'onenote read {path}' to view it.")));
                }
            };
            Ok(print_list(&items.unwrap_or_default(), Some(kind), terminal)?)
        }
        Command::NotebooksList(listing) => output_list(session.notebooks()?, listing, Some("notebook"), terminal),
        Command::SectionsList(notebook, listing) => output_list(session.sections(reference(notebook).as_deref())?, listing, Some("section"), terminal),
        Command::SectionGroupsList(notebook, listing) => output_list(session.section_groups(reference(notebook).as_deref())?, listing, None, terminal),
        Command::PagesList(section, listing) => output_list(session.pages(reference(section).as_deref())?, listing, Some("page"), terminal),
        Command::NotebooksGet(notebook) => Ok(format!("{}\n", session.get_notebook(normalize_ref(notebook))?.pretty())),
        Command::SectionsGet(section) => Ok(format!("{}\n", session.get_section(normalize_ref(section))?.pretty())),
        Command::PagesGet(page) => Ok(format!("{}\n", session.get_page(normalize_ref(page))?.pretty())),
        Command::Whoami | Command::Accounts => {
            let client = match auth::config()? {
                auth::Config::Placeholder => return Err(Fail::Notice(auth::notice()?)),
                auth::Config::Client(client) => client,
            };
            let cache = auth::Cache::read(&client)?;
            let accounts = cache.accounts();
            let mut out = String::new();
            if accounts.is_empty() {
                out.push_str(if *command == Command::Whoami {
                    "Not logged in. Run `onenote auth login` to authenticate.\n"
                } else {
                    "No accounts logged in. Run `onenote auth login` to authenticate.\n"
                });
            }
            for account in accounts {
                out.push_str(&format!("{}  ({})\n", account.username, account.name.as_deref().unwrap_or("")));
                if *command == Command::Whoami {
                    out.push_str(&format!("  tenant: {}  env: {}\n", account.tenant_id, account.environment));
                }
            }
            Ok(out)
        }
    }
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

    fn words(list: &[&str]) -> Vec<String> {
        list.iter().map(|word| word.to_string()).collect()
    }

    #[test]
    fn numbers_as_yargs_parser_sees_them() {
        for yes in ["1", "0", "12", "1.5", "1.", ".5", "-1", "1e3", "1e+3", "0x10", "0XfF", "0.5", "123456789012345678901"] {
            assert!(numeric(yes), "{yes}");
        }
        for no in ["1E3", "007", "01", "0-abc", "1-abc", "e3", "1e", "1e+", ".", "-", "1.2.3", "0x", "0xg", "x1", "", "1 ", "Infinity", "NaN"] {
            assert!(!numeric(no), "{no}");
        }
    }

    #[test]
    fn command_lines_are_taken_only_in_their_plain_spellings() {
        let taken = |list: &[&str]| parse(&words(list));
        assert_eq!(taken(&["ls"]), Some(Command::Ls(None)));
        assert_eq!(taken(&["list", "Work/Meetings"]), Some(Command::Ls(Some("Work/Meetings".into()))));
        assert_eq!(taken(&["notebooks", "ls", "--json", "--limit", "2"]), Some(Command::NotebooksList(Listing { json: true, limit: Some(2) })));
        assert_eq!(taken(&["notebooks", "list", "--limit=0"]), Some(Command::NotebooksList(Listing { json: false, limit: Some(0) })));
        assert_eq!(taken(&["sections", "list", "-n", "Work"]), Some(Command::SectionsList(Some("Work".into()), Listing::default())));
        assert_eq!(taken(&["sections", "list", "A", "--notebook=B"]), Some(Command::SectionsList(Some("A".into()), Listing::default())));
        assert_eq!(taken(&["pages", "ls", "--section-id", "0-abcdef0123456789"]), Some(Command::PagesList(Some("0-abcdef0123456789".into()), Listing::default())));
        assert_eq!(taken(&["pages", "get", "Work/Meetings/Retro"]), Some(Command::PagesGet("Work/Meetings/Retro".into())));
        assert_eq!(taken(&["auth", "whoami"]), Some(Command::Whoami));
        assert_eq!(taken(&["auth", "ls"]), Some(Command::Accounts));
        for yargs in [
            &["ls", "a", "b"][..],
            &["ls", "--json"],
            &["ls", ""],
            &["ls", "help"],
            &["ls", "1e3"],
            &["ls", "--"],
            &["ls", "-h"],
            &["notebooks"],
            &["notebooks", "get"],
            &["notebooks", "get", "a", "b"],
            &["notebooks", "list", "x"],
            &["notebooks", "list", "--json", "--json"],
            &["notebooks", "list", "--json", "true"],
            &["notebooks", "list", "--json=false"],
            &["notebooks", "list", "--no-json"],
            &["notebooks", "list", "--limit"],
            &["notebooks", "list", "--limit", "-1"],
            &["notebooks", "list", "--limit", "2.5"],
            &["notebooks", "list", "--limit", "02"],
            &["notebooks", "list", "--limit", "1", "--limit", "2"],
            &["sections", "list", "-n"],
            &["sections", "list", "-n", "A", "--notebook", "B"],
            &["sections", "list", "-n=A"],
            &["sections", "list", "--notebookId", "A"],
            &["sections", "list", "--section", "A"],
            &["pages", "list", "-n", "A"],
            &["pages", "get", "-s", "A"],
            &["auth", "whoami", "--json"],
            &["auth", "list", "x"],
            &["auth"],
        ] {
            assert_eq!(taken(yargs), None, "{yargs:?}");
        }
    }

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
