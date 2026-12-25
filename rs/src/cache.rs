//! The search index and the section files a sync leaves behind it: the parts
//! of src/cache.ts that need no network. `onenote reindex`, the search that
//! reads the section files, and what a sync writes (sync.rs).
//!
//! The files are the TypeScript's in every way (its schema to the letter, its
//! JSON), so that either implementation reads what the other has written.
//! What is different is what a command leaves that is stopped halfway:
//!
//! - a file is written beside its place and put there in one step, so that
//!   the one there is whole, old or new;
//! - of a section the `.one` file is written first, then the index, and last
//!   the `.json` file. A sync takes the `.json` file as the sign that a
//!   section is done, so one that was stopped is downloaded again. (The
//!   TypeScript writes the index last: stopped before that, it takes the
//!   section for done, and the search never finds it.)
//! - `reindex` builds the new tables in one transaction instead of removing
//!   the index first: until it is done the old one is there.

use std::collections::HashMap;
use std::fs;
use std::io::{self, Write};
use std::path::{Path, PathBuf};

use rusqlite::{params, Connection, OpenFlags};

use crate::js::{slice, text, units};
use crate::json::{self, Json};
use crate::one::{self, Anchor};
use crate::regex::re;
use crate::render::encode_uri_component;
use crate::HandBack;

/// Where the cache and the index are.
pub struct Places {
    /// `<package>/.onenote`
    pub root: PathBuf,
    /// `CACHE_DIR`
    pub cache: PathBuf,
    /// `SEARCH_DB_PATH`
    pub index: PathBuf,
}

pub fn places(package_root: &Path) -> Result<Places, HandBack> {
    let root = package_root.join(".onenote");
    let cache = match std::env::var("ONENOTE_CACHE_DIR") {
        Ok(dir) if !dir.is_empty() => PathBuf::from(dir),
        Ok(_) | Err(std::env::VarError::NotPresent) => root.join("cache"),
        Err(std::env::VarError::NotUnicode(_)) => return Err(HandBack),
    };
    Ok(Places { cache, index: root.join("search.db"), root })
}

// ── tags ─────────────────────────────────────────────────────────────────────

/// `PageTagInfo`
#[derive(Clone, Debug, Default, PartialEq)]
pub struct TagInfo {
    /// Each once, in order.
    pub tags: Vec<String>,
    /// The text of every element that has a tag.
    pub lines: Vec<(String, Vec<u16>)>,
}

/// By page GUID.
pub type Tags = HashMap<String, TagInfo>;

impl TagInfo {
    /// What `fetchTagsFromHtml` takes from a page's HTML.
    pub fn of(html: &str) -> TagInfo {
        let mut tags: Vec<String> = Vec::new();
        for found in re!(r#"data-tag="([^"]+)""#, "g").all(html) {
            for tag in tag_values(found.group(1)) {
                if !tags.contains(&tag) {
                    tags.push(tag);
                }
            }
        }
        tags.sort_by(|a, b| json::js_compare(a, b));
        TagInfo { tags, lines: tag_lines(html) }
    }

    pub fn has(&self, tag: &str) -> bool {
        self.tags.iter().any(|t| t == tag)
    }

    /// The `tags` column: `|star|to-do|`.
    pub fn column(&self) -> Option<String> {
        (!self.tags.is_empty()).then(|| format!("|{}|", self.tags.join("|")))
    }

    /// The `tag_lines` column: `[{"tag":…,"text":…}]`.
    pub fn lines_column(&self) -> Option<String> {
        let mut out = String::new();
        for (tag, text) in &self.lines {
            out.push_str(if out.is_empty() { "[{\"tag\":" } else { ",{\"tag\":" });
            json::write_string(&mut out, tag);
            out.push_str(",\"text\":");
            json::write_units(&mut out, text);
            out.push('}');
        }
        (!out.is_empty()).then(|| out + "]")
    }
}

/// `value.split(/[\s,]+/).filter(Boolean)`
fn tag_values(value: &str) -> impl Iterator<Item = String> + '_ {
    value.split(|c: char| c == ',' || json::is_js_whitespace(c)).filter(|tag| !tag.is_empty()).map(str::to_string)
}

/// `extractTagLines(html)`
fn tag_lines(html: &str) -> Vec<(String, Vec<u16>)> {
    let mut lines = Vec::new();
    for found in re!(r#"<(\w+)([^>]*?)\s+data-tag="([^"]+)"([^>]*)>([\s\S]*?)<\/\1>"#, "gi").all(html) {
        let text = strip_html(found.group(5));
        let text = slice(&text, 0, 200);
        if !text.is_empty() {
            lines.extend(tag_values(found.group(3)).map(|tag| (tag, text.to_vec())));
        }
    }
    lines
}

/// `stripHtml(s)`
fn strip_html(html: &str) -> Vec<u16> {
    let mut plain = re!("<[^>]+>", "g").put(html, " ");
    for (entity, character) in [("&nbsp;", " "), ("&amp;", "&"), ("&lt;", "<"), ("&gt;", ">"), ("&quot;", "\"")] {
        plain = plain.replace(entity, character);
    }
    let mut out = Vec::new();
    let mut at = 0;
    for found in re!(r"&#(\d+);", "g").all(&plain) {
        out.extend(plain[at..found.start].encode_utf16());
        // `String.fromCharCode(parseInt(n, 10))`: the number modulo 65536.
        let code: f64 = found.group(1).parse().unwrap_or(0.0);
        out.push(if code.is_finite() { (code % 65536.0) as u16 } else { 0 });
        at = found.end;
    }
    out.extend(plain[at..].encode_utf16());
    crate::js::squeeze(&out)
}

// ── the index ────────────────────────────────────────────────────────────────

/// The tables, in the TypeScript's words: SQLite keeps them.
const PAGES: &str = "
    CREATE TABLE IF NOT EXISTS pages (
      id INTEGER PRIMARY KEY,
      section TEXT NOT NULL,
      notebook TEXT NOT NULL,
      title TEXT,
      body TEXT,
      web_url TEXT,
      page_guid TEXT,
      has_todo INTEGER DEFAULT NULL,
      has_done INTEGER DEFAULT NULL,
      tags TEXT DEFAULT NULL,
      tag_lines TEXT DEFAULT NULL,
      account TEXT DEFAULT NULL,
      last_modified TEXT DEFAULT NULL
    )
  ";
const BY_SECTION: &str = "CREATE INDEX IF NOT EXISTS pages_section ON pages(section, notebook)";
const FULL_TEXT: &str = r#"
    CREATE VIRTUAL TABLE IF NOT EXISTS pages_fts USING fts5(
      title, body,
      content="",
      tokenize="unicode61"
    )
  "#;
/// Columns an index of an older version lacks.
const ADDED: [&str; 6] = ["has_todo INTEGER", "has_done INTEGER", "tags TEXT", "tag_lines TEXT", "account TEXT", "last_modified TEXT"];

fn tables(db: &Connection) -> rusqlite::Result<()> {
    db.execute(PAGES, [])?;
    for column in ADDED {
        let name = column.split(' ').next().unwrap_or(column);
        let there: i64 = db.query_row("SELECT COUNT(*) FROM pragma_table_info('pages') WHERE name=?", [name], |row| row.get(0))?;
        if there == 0 {
            db.execute(&format!("ALTER TABLE pages ADD COLUMN {column} DEFAULT NULL"), [])?;
        }
    }
    db.execute(BY_SECTION, [])?;
    db.execute(FULL_TEXT, [])?;
    Ok(())
}

/// The connection without the tables.
fn open_bare(index: &Path) -> rusqlite::Result<Connection> {
    let db = Connection::open(index)?;
    db.busy_timeout(std::time::Duration::from_secs(30))?;
    db.query_row("PRAGMA journal_mode=WAL", [], |_| Ok(()))?;
    Ok(db)
}

/// `openSearchDb()`
pub fn open_index(places: &Places) -> rusqlite::Result<Connection> {
    let db = open_bare(&places.index)?;
    tables(&db)?;
    Ok(db)
}

/// `db.close()`, leaving beside the index what the runtime needs there: on
/// macOS its SQLite is the system's, which opens an index in WAL mode
/// read-only only where the `-wal` file is (search.rs,
/// `openable_by_the_runtime`), so an empty one stays, as after a sync of
/// the TypeScript's.
pub fn close_index(db: Connection) {
    if cfg!(target_os = "macos") {
        let _ = db.query_row("PRAGMA wal_checkpoint(TRUNCATE)", [], |_| Ok(()));
        let mut keep: std::os::raw::c_int = 1;
        // SAFETY: the handle is open, and this operation reads and writes one
        // int.
        unsafe {
            rusqlite::ffi::sqlite3_file_control(db.handle(), c"main".as_ptr(), rusqlite::ffi::SQLITE_FCNTL_PERSIST_WAL, std::ptr::from_mut(&mut keep).cast());
        }
    }
    let _ = db.close();
}

/// The message of an error of SQLite's, as bun has it.
pub fn message(error: rusqlite::Error) -> String {
    match error {
        rusqlite::Error::SqliteFailure(_, Some(message)) => message,
        error => error.to_string(),
    }
}

/// A page of the list Graph gives (`officialPages`).
#[derive(Clone, Debug)]
pub struct Official {
    /// `pageGuidFromWebUrl(webUrl)`
    pub guid: Option<String>,
    pub title: String,
    pub web_url: String,
    pub api_id: Option<String>,
}

/// A page found in the file, as it is kept in the `.json` file.
#[derive(Clone, Debug)]
pub struct Page {
    pub title: Vec<u16>,
    pub body: Vec<u16>,
    pub guid: Option<String>,
    pub official_url: Option<String>,
}

/// What `upsertSectionToIndex` is called with.
pub struct Section<'a> {
    pub section: &'a str,
    pub notebook: &'a str,
    pub web_url: &'a str,
    pub pages: &'a [Page],
    pub file: Option<&'a [u8]>,
    pub anchors: &'a [Anchor],
    pub official: &'a [Official],
    /// `None` when the pages' HTML was not asked for.
    pub tags: Option<&'a Tags>,
    pub account: Option<&'a str>,
    pub last_modified: Option<&'a str>,
}

const INSERT: &str = "INSERT INTO pages(section, notebook, title, body, web_url, page_guid, has_todo, has_done, tags, tag_lines, account, last_modified) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)";

/// `upsertSectionToIndex`, within a transaction of the caller's.
pub fn put_section(db: &Connection, s: &Section) -> rusqlite::Result<()> {
    let mut official: HashMap<&str, &Official> = HashMap::new();
    for page in s.official {
        if let Some(guid) = page.guid.as_deref().filter(|guid| !guid.is_empty() && !page.web_url.is_empty()) {
            official.insert(guid, page);
        }
    }
    // Only this account's pages, and those nobody knows the account of:
    // another account may have a section of the same name in a notebook of
    // the same name.
    let of_section = params![s.section, s.notebook, s.account];
    db.execute("INSERT INTO pages_fts(pages_fts, rowid, title, body)\n       SELECT 'delete', id, title, body FROM pages WHERE section=? AND notebook=? AND (account IS NULL OR account IS ?)", of_section)?;
    db.execute("DELETE FROM pages WHERE section=? AND notebook=? AND (account IS NULL OR account IS ?)", of_section)?;
    let mut insert = db.prepare_cached(INSERT)?;
    match s.file {
        Some(file) if !s.anchors.is_empty() => {
            let mut sorted: Vec<&Anchor> = s.anchors.iter().collect();
            sorted.sort_by_key(|anchor| anchor.offset);
            let guids: Vec<&str> = sorted.iter().map(|anchor| anchor.guid.as_str()).collect();
            let boxes = one::boxes(file, &guids);
            let bodies: HashMap<&str, &[u16]> = s.pages.iter().filter_map(|page| Some((page.guid.as_deref()?, page.body.as_slice()))).collect();
            for (at, anchor) in sorted.iter().enumerate() {
                let guid = anchor.guid.as_str();
                let end = sorted.get(at + 1).map_or(file.len(), |next| next.offset);
                let mut body = bodies.get(guid).copied().unwrap_or_default().to_vec();
                body.push(0x20);
                body.extend(one::page_text(file, anchor.offset, end));
                let body = one::clean_body(slice(&body, 0, one::BODY_LIMIT));
                let official = official.get(guid);
                let url = official.map_or_else(|| page_url(s.web_url, &anchor.title, Some(guid)), |page| page.web_url.clone());
                // What the page's HTML says, for a page that was asked for;
                // otherwise what the file says.
                let info = s.tags.and_then(|tags| tags.get(guid));
                let ticked = |tag: &str, found: bool| match s.tags {
                    Some(_) if official.is_some() => info.is_some_and(|info| info.has(tag)),
                    _ => found,
                };
                insert.execute(params![
                    s.section,
                    s.notebook,
                    official.map_or_else(|| text(&anchor.title), |page| page.title.clone()),
                    text(&body),
                    url,
                    guid,
                    ticked("to-do", boxes.todo.contains(guid)),
                    ticked("to-do:completed", boxes.done.contains(guid)),
                    info.and_then(TagInfo::column),
                    info.and_then(TagInfo::lines_column),
                    s.account,
                    s.last_modified,
                ])?;
            }
        }
        _ => {
            for page in s.pages {
                let url = page.official_url.clone().unwrap_or_else(|| page_url(s.web_url, &page.title, page.guid.as_deref()));
                insert.execute(params![
                    s.section,
                    s.notebook,
                    text(&page.title),
                    text(&one::clean_body(&page.body)),
                    url,
                    page.guid.as_deref().unwrap_or(""),
                    None::<bool>,
                    None::<bool>,
                    None::<String>,
                    None::<String>,
                    s.account,
                    s.last_modified,
                ])?;
            }
        }
    }
    db.execute("INSERT INTO pages_fts(rowid, title, body)\n       SELECT id, title, body FROM pages WHERE section=? AND notebook=? AND account IS ?", of_section)?;
    Ok(())
}

/// `buildPageUrl(sectionUrl, title, guid)`. (For a title with half an emoji
/// in it, which `encodeURIComponent` throws for, the half becomes U+FFFD.)
pub fn page_url(section_url: &str, title: &[u16], guid: Option<&str>) -> String {
    let Some(guid) = guid.filter(|guid| !guid.is_empty() && !section_url.is_empty()) else { return section_url.to_string() };
    let title = text(title).replace('\\', "\\\\").replace(')', "\\)").replace('|', "\\|");
    let mut encoded = String::new();
    for c in encode_uri_component(&format!("target({title}|{guid}/)")).chars() {
        match c {
            '!' | '\'' | '(' | ')' | '*' => encoded.push_str(&format!("%{:02X}", c as u32)),
            c => encoded.push(c),
        }
    }
    format!("{section_url}{}wd={encoded}", if section_url.contains('?') { '&' } else { '?' })
}

// ── files ────────────────────────────────────────────────────────────────────

/// `writeFile(path, bytes)`, in one step: whoever reads `path` finds what was
/// there or what is new, whole, and so does the next command after this one
/// was killed or the machine lost its power.
pub fn write_whole(path: &Path, bytes: &[u8]) -> io::Result<()> {
    // A link stays a link.
    let path = fs::canonicalize(path).unwrap_or_else(|_| path.to_path_buf());
    let new = path.with_file_name(format!(".sync-{}.new", std::process::id()));
    let written = fs::File::create(&new).and_then(|mut file| {
        file.write_all(bytes)?;
        file.sync_all()
    });
    let done = written.and_then(|()| fs::rename(&new, &path));
    if done.is_err() {
        let _ = fs::remove_file(&new);
    }
    done
}

/// Removes what commands that were killed have left of `write_whole` in
/// `dir`: files of an hour ago and older, so that none is in use.
pub fn sweep(dir: &Path) {
    let Ok(entries) = fs::read_dir(dir) else { return };
    for entry in entries.flatten() {
        let name = entry.file_name();
        let old = || entry.metadata().and_then(|meta| meta.modified()).is_ok_and(|at| at.elapsed().is_ok_and(|age| age.as_secs() > 3600));
        if name.to_str().is_some_and(|name| name.starts_with(".sync-") && name.ends_with(".new")) && old() {
            let _ = fs::remove_file(entry.path());
        }
    }
}

/// `readdir(dir)`: in the order the system gives, as bun does.
fn names(dir: &Path) -> io::Result<Vec<std::ffi::OsString>> {
    fs::read_dir(dir)?.map(|entry| entry.map(|entry| entry.file_name())).collect()
}

fn ends_with(name: &std::ffi::OsStr, end: &str) -> bool {
    name.as_encoded_bytes().ends_with(end.as_bytes())
}

/// `listStoredSections()`: the `.json` file of every section in the cache,
/// which `reindex` and the search without an index read:
/// `<account>/<notebook>/`, and `<notebook>/` from before there were accounts.
/// With each the name of the account's directory. `None` when there is no
/// cache directory.
fn section_files(cache: &Path) -> Option<Vec<(PathBuf, Option<std::ffi::OsString>)>> {
    let is_dir = |path: &Path| fs::metadata(path).is_ok_and(|meta| meta.is_dir());
    let mut files = Vec::new();
    for top in names(cache).ok()? {
        let dir = cache.join(&top);
        if !is_dir(&dir) {
            continue;
        }
        for name in names(&dir).unwrap_or_default() {
            let path = dir.join(&name);
            if is_dir(&path) {
                files.extend(names(&path).unwrap_or_default().into_iter().filter(|name| ends_with(name, ".json")).map(|name| (path.join(name), Some(top.clone()))));
            } else if ends_with(&name, ".json") {
                files.push((path, None));
            }
        }
    }
    Some(files)
}

/// The accounts an index has pages of, by the name of their directory. The
/// files of an older version do not say whose they are.
fn accounts_of(index: &Connection) -> HashMap<String, String> {
    let read = || -> rusqlite::Result<HashMap<String, String>> {
        let mut found = index.prepare("SELECT DISTINCT account FROM pages WHERE typeof(account) = 'text' ORDER BY account")?;
        let emails = found.query_map([], |row| row.get::<_, String>(0))?.collect::<rusqlite::Result<Vec<_>>>()?;
        Ok(emails.into_iter().map(|email| (account_dir(&email), email)).collect())
    };
    read().unwrap_or_default()
}

/// `migrateLegacyCacheToAccount`: a cache from before there were accounts
/// becomes the first account's.
pub fn migrate(places: &Places, email: &str, log: &mut dyn FnMut(&str)) {
    let own = account_dir(email);
    let Ok(entries) = names(&places.cache) else { return };
    let mut to_move = Vec::new();
    for name in entries {
        if name.as_encoded_bytes().starts_with(b".") || name == own.as_str() {
            continue;
        }
        let dir = places.cache.join(&name);
        let Ok(files) = names(&dir) else { continue };
        let notebook = files.iter().any(|file| ends_with(file, ".json") || ends_with(file, ".one"));
        if notebook && !files.iter().any(|file| fs::metadata(dir.join(file)).is_ok_and(|meta| meta.is_dir())) {
            to_move.push(name);
        }
    }
    if to_move.is_empty() {
        return;
    }
    log(&format!("Migrating {} legacy notebook cache dir(s) to {email}/...", to_move.len()));
    let own = places.cache.join(own);
    let _ = fs::create_dir_all(&own);
    for name in to_move {
        let _ = fs::rename(places.cache.join(&name), own.join(&name));
    }
}

/// `accountDirName(email)`: each unit that is not plain becomes `_`.
pub fn account_dir(email: &str) -> String {
    email.encode_utf16().map(|unit| u8::try_from(unit).ok().filter(|b| b.is_ascii_alphanumeric() || b"._-".contains(b)).map_or('_', char::from)).collect()
}

/// `isCacheEmpty()`
pub fn is_empty(places: &Places) -> bool {
    let pages = Connection::open_with_flags(&places.index, OpenFlags::SQLITE_OPEN_READ_ONLY).and_then(|db| db.query_row("SELECT COUNT(*) as c FROM pages", [], |row| row.get::<_, i64>(0)));
    if pages.is_ok_and(|pages| pages > 0) {
        return false;
    }
    let sections = |names: &[std::ffi::OsString]| names.iter().any(|name| ends_with(name, ".json"));
    // Something at the top that cannot be looked at ends the look.
    let look = || -> io::Result<bool> {
        for top in names(&places.cache)? {
            let top = places.cache.join(top);
            if !fs::metadata(&top)?.is_dir() {
                continue;
            }
            let level = names(&top)?;
            if sections(&level) || level.iter().any(|name| names(&top.join(name)).is_ok_and(|level| sections(&level))) {
                return Ok(false);
            }
        }
        Ok(true)
    };
    look().unwrap_or(true)
}

// ── section files ────────────────────────────────────────────────────────────

/// A `.json` file, as far as it is read.
struct Stored {
    section: String,
    notebook: String,
    web_url: String,
    pages: Vec<Page>,
    /// `None` when there is no such list.
    anchors: Option<Vec<Anchor>>,
    official: Vec<Official>,
    account: Option<String>,
    last_modified: Option<String>,
}

/// A value the TypeScript would take but no sync writes.
struct Odd;

/// `Ok(None)` for a file that the TypeScript passes over.
fn stored(path: &Path) -> Result<Option<Stored>, Odd> {
    let Ok(bytes) = fs::read(path) else { return Ok(None) };
    let content = String::from_utf8_lossy(&bytes);
    let data = match json::parse_any(&content) {
        Ok(Json::Obj(data)) => data,
        Ok(Json::Null) | Err(json::ParseError::Syntax) => return Ok(None),
        _ => return Err(Odd),
    };
    let string = |value: Option<&Json>| match value {
        None | Some(Json::Null) => Ok(None),
        Some(Json::Str(text)) => Ok(Some(text.clone())),
        Some(_) => Err(Odd),
    };
    let list = |name: &str| match data.get(name) {
        None | Some(Json::Null) => Ok(None),
        Some(Json::Arr(items)) => items.iter().map(|item| item.as_object().ok_or(Odd)).collect::<Result<Vec<_>, _>>().map(Some),
        Some(_) => Err(Odd),
    };
    let mut pages = Vec::new();
    for page in list("pages")?.unwrap_or_default() {
        pages.push(Page {
            title: units(&string(page.get("title"))?.unwrap_or_default()),
            body: units(&string(page.get("body"))?.unwrap_or_default()),
            guid: string(page.get("pageGuid"))?,
            official_url: string(page.get("officialUrl"))?,
        });
    }
    let anchors = match list("anchors")? {
        None => None,
        Some(items) => {
            let mut anchors = Vec::new();
            for anchor in items {
                let offset = match anchor.get("offset") {
                    Some(Json::Num(n)) if *n >= 0.0 && n.fract() == 0.0 && *n < 1e15 => *n as usize,
                    _ => return Err(Odd),
                };
                anchors.push(Anchor { offset, guid: string(anchor.get("guid"))?.ok_or(Odd)?, title: units(&string(anchor.get("title"))?.ok_or(Odd)?) });
            }
            Some(anchors)
        }
    };
    let mut official = Vec::new();
    for page in list("officialPages")?.unwrap_or_default() {
        official.push(Official {
            guid: string(page.get("guid"))?,
            title: string(page.get("title"))?.unwrap_or_default(),
            web_url: string(page.get("webUrl"))?.unwrap_or_default(),
            api_id: None,
        });
    }
    let (section, notebook) = match (string(data.get("section"))?, string(data.get("notebook"))?) {
        (Some(section), Some(notebook)) => (section, notebook),
        // The index takes no page without them.
        _ if !pages.is_empty() || anchors.as_ref().is_some_and(|anchors| !anchors.is_empty()) => return Ok(None),
        _ => return Err(Odd),
    };
    Ok(Some(Stored {
        section,
        notebook,
        web_url: string(data.get("webUrl"))?.unwrap_or_default(),
        pages,
        anchors,
        official,
        account: string(data.get("account"))?,
        last_modified: string(data.get("lastModified"))?,
    }))
}

/// `indexStoredSection`: puts a section into the index from the files a sync
/// has kept, within a transaction of the caller's.
fn put_stored(db: &Connection, path: &Path, stored: &Stored, account: Option<&str>) -> rusqlite::Result<()> {
    let file = file_beside(path);
    put_section(
        db,
        &Section {
            section: &stored.section,
            notebook: &stored.notebook,
            web_url: &stored.web_url,
            pages: &stored.pages,
            file: file.as_deref(),
            anchors: stored.anchors.as_deref().unwrap_or_default(),
            official: &stored.official,
            tags: None,
            account,
            last_modified: stored.last_modified.as_deref(),
        },
    )
}

/// Puts a section that has not changed back into an index that has lost it
/// (removed, or rebuilt without it). A file no sync has written is left out.
pub fn put_back(db: &Connection, path: &Path, section: &str, notebook: &str, account: &str) -> rusqlite::Result<()> {
    let indexed: i64 = db.query_row("SELECT COUNT(*) as c FROM pages WHERE section=? AND notebook=? AND account IS ?", [section, notebook, account], |row| row.get(0))?;
    if indexed > 0 {
        return Ok(());
    }
    let Ok(Some(mut stored)) = stored(path) else { return Ok(()) };
    (stored.section, stored.notebook) = (section.to_string(), notebook.to_string());
    let all = db.unchecked_transaction()?;
    put_stored(&all, path, &stored, Some(account))?;
    all.commit()
}

fn file_beside(json: &Path) -> Option<Vec<u8>> {
    fs::read(json.with_extension("one")).ok()
}

/// `onenote reindex`: what it prints. The new tables replace the old ones in
/// one step; `HandBack` leaves the index as it was.
pub fn reindex(places: &Places) -> Result<String, HandBack> {
    fs::create_dir_all(&places.root).map_err(|_| HandBack)?;
    let mut db = match open_bare(&places.index) {
        Ok(db) => db,
        // Nothing that was an index.
        Err(rusqlite::Error::SqliteFailure(error, _)) if error.code == rusqlite::ErrorCode::NotADatabase => {
            for end in ["", "-shm", "-wal"] {
                let mut file = places.index.clone().into_os_string();
                file.push(end);
                let _ = fs::remove_file(file);
            }
            open_bare(&places.index).map_err(|_| HandBack)?
        }
        Err(_) => return Err(HandBack),
    };
    let build = |db: &mut Connection| -> Result<Option<usize>, HandBack> {
        let mut all = db.transaction_with_behavior(rusqlite::TransactionBehavior::Immediate).map_err(|_| HandBack)?;
        let emails = accounts_of(&all);
        all.execute_batch("DROP TABLE IF EXISTS pages_fts; DROP TABLE IF EXISTS pages;").map_err(|_| HandBack)?;
        tables(&all).map_err(|_| HandBack)?;
        let files = section_files(&places.cache);
        let mut count = 0;
        for (path, dir) in files.iter().flatten() {
            let Some(stored) = stored(path).map_err(|Odd| HandBack)? else { continue };
            let known = || emails.get(dir.as_ref()?.to_str()?).map(String::as_str);
            let account = stored.account.as_deref().or_else(known);
            let one = all.savepoint().map_err(|_| HandBack)?;
            put_stored(&one, path, &stored, account).and_then(|()| one.commit()).map_err(|_| HandBack)?;
            count += 1;
        }
        all.commit().map_err(|_| HandBack)?;
        Ok(files.map(|_| count))
    };
    let count = build(&mut db);
    if count.is_ok() {
        // Gives back the room of the old tables. The index is good without it.
        let _ = db.execute_batch("VACUUM");
    }
    close_index(db);
    Ok(count?.map_or(String::new(), |count| format!("Search index rebuilt: {count} sections indexed.\n")))
}

/// A page the search found in a section file.
pub struct Hit {
    pub title: Vec<u16>,
    pub body: Vec<u16>,
    pub section: String,
    pub notebook: String,
    pub web_url: String,
}

/// The search of `searchLocal` where the index cannot answer: the section
/// files are read (`searchSection`). It knows no tags, no filters and no
/// limit. After a sync, when nothing can be handed back (`late`), a file that
/// no sync has written is passed over.
pub fn scan(places: &Places, query: &[u16], late: bool, excerpt: &dyn Fn(&[u16], &[u16]) -> Result<Vec<u16>, HandBack>) -> Result<Vec<Hit>, HandBack> {
    let mut hits = Vec::new();
    for (path, _) in section_files(&places.cache).unwrap_or_default() {
        // (The runtime does not come to an end for a query without a letter.)
        let found = if query.is_empty() { Err(HandBack) } else { scan_file(&path, query, excerpt) };
        match found {
            Ok(found) => hits.extend(found),
            Err(HandBack) if late => {}
            Err(HandBack) => return Err(HandBack),
        }
    }
    Ok(hits)
}

fn scan_file(path: &Path, query: &[u16], excerpt: &dyn Fn(&[u16], &[u16]) -> Result<Vec<u16>, HandBack>) -> Result<Vec<Hit>, HandBack> {
    let mut hits = Vec::new();
    let Some(mut stored) = stored(path).map_err(|Odd| HandBack)? else { return Ok(hits) };
    let file = file_beside(path);
    if let (Some(file), Some(anchors)) = (&file, &mut stored.anchors) {
        // Half an emoji in a title is an escape in the JSON, which json.rs
        // reads as U+FFFD; the file still has it.
        if anchors.iter().any(|anchor| anchor.title.contains(&0xFFFD)) {
            let whole = one::page_guids(file);
            for anchor in anchors {
                if let Some(found) = whole.iter().find(|found| found.guid == anchor.guid && found.offset == anchor.offset) {
                    anchor.title.clone_from(&found.title);
                }
            }
        }
    }
    let mut hit = |title: Vec<u16>, body: Vec<u16>, web_url: String| hits.push(Hit { title, body, section: stored.section.clone(), notebook: stored.notebook.clone(), web_url });
    if let (Some(file), Some(anchors)) = (&file, &stored.anchors) {
        // Each page once, at the first place.
        let mut pages: Vec<(usize, usize)> = Vec::new();
        for at in one::find_text(file, query) {
            if let Some(page) = one::owner(file, anchors, at) {
                if !pages.iter().any(|(known, _)| anchors[*known].guid == anchors[page].guid) {
                    pages.push((page, at));
                }
            }
        }
        for (page, at) in pages {
            let anchor = &anchors[page];
            let guid = Some(anchor.guid.as_str()).filter(|guid| !guid.is_empty());
            let body = stored.pages.iter().rev().find(|page| guid.is_some() && page.guid.as_deref() == guid && !page.body.is_empty());
            let official = stored.official.iter().rev().find(|page| guid.is_some() && page.guid.as_deref() == guid && !page.web_url.is_empty());
            let context = body.map_or_else(|| one::context(file, at, query), |page| page.body.clone());
            hit(
                official.map_or_else(|| anchor.title.clone(), |page| units(&page.title)),
                excerpt(&context, query)?,
                official.map_or_else(|| page_url(&stored.web_url, &anchor.title, guid), |page| page.web_url.clone()),
            );
        }
    } else {
        let wanted = crate::js::to_lower_case(query).ok_or(HandBack)?;
        for page in &stored.pages {
            if crate::js::index_of(&crate::js::to_lower_case_for(&page.body, &wanted).ok_or(HandBack)?, &wanted).is_some() {
                let url = page.official_url.clone().unwrap_or_else(|| page_url(&stored.web_url, &page.title, page.guid.as_deref()));
                hit(page.title.clone(), excerpt(&page.body, query)?, url);
            }
        }
    }
    Ok(hits)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn tags_are_read_from_html() {
        let info = TagInfo::of(r#"<p data-tag="to-do, star">Buy <b>milk</b> &amp; &#8364;&#65601;</p><LI id="x" data-tag="to-do:completed">Done&nbsp;it</li><p data-tag="star"> </p><p data-tag="idea">open"#);
        assert_eq!(info.tags, ["idea", "star", "to-do", "to-do:completed"]);
        assert_eq!(info.column().as_deref(), Some("|idea|star|to-do|to-do:completed|"));
        assert_eq!(info.lines.iter().map(|(tag, line)| format!("{tag}={}", text(line))).collect::<Vec<_>>(), ["to-do=Buy milk & \u{20ac}A", "star=Buy milk & \u{20ac}A", "to-do:completed=Done it"]);
        assert_eq!(TagInfo::default().lines_column(), None);
    }

    #[test]
    fn half_an_emoji_is_escaped() {
        let info = TagInfo { tags: vec![], lines: vec![("a\"".into(), vec![0x61, 0xD83D])] };
        assert_eq!(info.lines_column().as_deref(), Some(r#"[{"tag":"a\"","text":"a\ud83d"}]"#));
    }

    #[test]
    fn a_page_address_is_onenotes() {
        let url = |section: &str, title: &str| page_url(section, &units(title), Some("g-1"));
        assert_eq!(url("https://x.example/a.one", "Plan (Q3) | b"), "https://x.example/a.one?wd=target%28Plan%20%28Q3%5C%29%20%5C%7C%20b%7Cg-1%2F%29");
        assert_eq!(url("https://x.example/a?b=c", "x"), "https://x.example/a?b=c&wd=target%28x%7Cg-1%2F%29");
        assert_eq!(url("", "x"), "");
        assert_eq!(account_dir("a+b@\u{e9}\u{1f600}.example"), "a_b____.example");
    }

    #[test]
    fn a_file_is_replaced_whole() {
        let dir = std::env::temp_dir().join(format!("onenote-cache-{}", std::process::id()));
        fs::create_dir_all(&dir).unwrap();
        let file = dir.join("a.json");
        write_whole(&file, b"one").unwrap();
        write_whole(&file, b"two").unwrap();
        assert_eq!(fs::read(&file).unwrap(), b"two");
        std::os::unix::fs::symlink(&file, dir.join("link")).unwrap();
        write_whole(&dir.join("link"), b"three").unwrap();
        assert_eq!(fs::read(&file).unwrap(), b"three");
        fs::write(dir.join(".sync-1.new"), b"").unwrap();
        sweep(&dir);
        assert!(dir.join(".sync-1.new").exists());
        let old = std::time::SystemTime::now() - std::time::Duration::from_secs(7200);
        fs::File::options().write(true).open(dir.join(".sync-1.new")).unwrap().set_modified(old).unwrap();
        sweep(&dir);
        assert_eq!(names(&dir).unwrap().len(), 2);
        fs::remove_dir_all(&dir).unwrap();
    }
}
