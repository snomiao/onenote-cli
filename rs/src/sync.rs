//! `onenote sync` (`syncCache` in src/cache.ts): downloads the sections of
//! every notebook of every account, finds the pages in them and puts them
//! into the search index (cache.rs).
//!
//! It takes minutes, shows what it does and leaves files, so nothing is
//! handed back once it has begun. `prepare` finds out before that whether it
//! can all be done here. What goes wrong later ends the account it happened
//! in; the others are still synced, and `run` returns which failed and why.

use std::path::{Path, PathBuf};

use rusqlite::{params, Connection};

use crate::cache::{self, Official, Page, Places, Section, TagInfo, Tags};
use crate::graph::{Fail, Graph, Res};
use crate::js::{index_of, slice, text, to_lower_case, units};
use crate::json::{self, js_compare, Json};
use crate::progress::{pretty_bytes, Event, Progress, Status};
use crate::regex::re;
use crate::render::encode_uri_component;
use crate::{auth, jsurl, one, HandBack};

/// `SyncFilter`: parts of names, in any case.
#[derive(Default)]
pub struct Filter {
    pub account: Option<String>,
    pub notebook: Option<String>,
    pub section: Option<String>,
}

/// `matchesFilter(value, filter)`
fn matches(value: &str, filter: &Option<String>) -> bool {
    // (Where the runtime's lower case is not certain, Rust's.)
    let lower = |text: &str| to_lower_case(&units(text)).unwrap_or_else(|| units(&text.to_lowercase()));
    match filter.as_deref().filter(|filter| !filter.is_empty()) {
        None => true,
        Some(filter) => index_of(&lower(value), &lower(filter)).is_some(),
    }
}

/// The accounts to sync, once it is certain that it can be done here.
pub struct Plan {
    all: Vec<auth::Account>,
    chosen: Vec<auth::Account>,
}

/// Everything that can still hand back. Nothing is changed, except that the
/// directories are there afterwards, as they are after the TypeScript.
pub fn prepare(places: &Places, filter: &Filter) -> Res<Plan> {
    for filter in [&filter.account, &filter.notebook, &filter.section].into_iter().flatten() {
        to_lower_case(&units(filter)).ok_or(HandBack)?;
    }
    let client = auth::config()?;
    let plan = match &client {
        auth::Config::Placeholder => None,
        auth::Config::Client(client) => {
            let cache = auth::Cache::read(client)?;
            let all = cache.accounts().to_vec();
            let chosen: Vec<auth::Account> = all.iter().filter(|account| matches(&account.username, &filter.account)).cloned().collect();
            for account in &chosen {
                // `find((a) => a.homeAccountId === …)`: the first of that id.
                let account = all.iter().find(|a| a.home_account_id == account.home_account_id).ok_or(HandBack)?;
                if let auth::Found::Stale(_) = cache.access_token_of(account)? {
                    cache.refresh_token_of(account)?;
                }
            }
            Some(Plan { all, chosen })
        }
    };
    if cfg!(not(feature = "net")) {
        return Err(Fail::HandBack);
    }
    for dir in [&places.cache, &places.root] {
        std::fs::create_dir_all(dir).map_err(|_| HandBack)?;
    }
    plan.ok_or(()).or_else(|()| Err(Fail::Notice(auth::notice()?)))
}

/// Why an account was given up: the message of the error.
type Done<T> = Result<T, String>;

fn told(fail: Fail) -> String {
    fail.message().unwrap_or_else(|| "The access token is gone. Run the command again.".into())
}

/// `SyncFailure`: an account that could not be synced to the end, and why.
pub struct Failure {
    pub account: String,
    pub message: String,
}

/// `syncCache`. From here on nothing is handed back.
pub fn run(plan: &Plan, graph: &Graph, places: &Places, filter: &Filter, out: &mut Progress) -> Vec<Failure> {
    let mut failures = Vec::new();
    let Some(first) = plan.all.first() else {
        out.log("No accounts logged in. Run `onenote auth login` first.");
        return failures;
    };
    cache::migrate(places, &first.username, &mut |text| out.log(text));
    let accounts = &plan.chosen;
    let names = |accounts: &[auth::Account]| accounts.iter().map(|account| account.username.as_str()).collect::<Vec<_>>().join(", ");
    if accounts.is_empty() {
        let text = format!("No account matches --account={}. Available: {}", filter.account.as_deref().unwrap_or("undefined"), names(&plan.all));
        out.log(&text);
        out.emit(Event::Hint { text: &text });
        return failures;
    }
    if filter.account.as_deref().is_none_or(str::is_empty) && plan.all.len() > 1 {
        out.emit(Event::Hint { text: &format!("{} accounts \u{2014} limit with --account=<email>", plan.all.len()) });
    }
    out.log(&format!("Syncing {} account{}: {}", accounts.len(), if accounts.len() > 1 { "s" } else { "" }, names(accounts)));
    for (at, account) in accounts.iter().enumerate() {
        let email = &account.username;
        graph.use_account(Some(&account.home_account_id));
        out.emit(Event::Account { email, index: at + 1, total: accounts.len() });
        out.log(&format!("\n=== {email} ==="));
        if let Err(message) = (Sync { graph, places, email }).account(filter, out) {
            out.log(&format!("  [error] {email}: {message}"));
            failures.push(Failure { account: email.clone(), message });
        }
    }
    graph.use_account(None);
    failures
}

/// A section to sync.
struct Work<'a> {
    notebook: &'a str,
    name: String,
    /// `<cache>/<account>/<notebook>`
    dir: PathBuf,
    /// `sec.lastModifiedDateTime ?? ""`
    last_modified: String,
    size: u64,
    from: From,
}

enum From {
    /// The `.one` file in OneDrive.
    Drive(String),
    /// `apiOnly`: the pages one by one, by the section's id.
    Api(String),
}

/// A value of an answer that has to be text to go on.
fn need<'a>(item: &'a Json, key: &str) -> Done<&'a str> {
    at(item, &[key]).and_then(Json::as_str).ok_or_else(|| format!("Microsoft Graph gave an item without {key}."))
}

/// `item?.a?.b`, where a missing value and null are both `None`.
fn at<'a>(item: &'a Json, keys: &[&str]) -> Option<&'a Json> {
    keys.iter().try_fold(item, |at, key| at.prop_nullish(key).ok().flatten())
}

fn text_at(item: &Json, keys: &[&str]) -> String {
    at(item, keys).map(Json::to_text).unwrap_or_default()
}

/// `data.value ?? []`; `None` when it is no list.
fn value(data: &Json) -> Option<&[Json]> {
    match at(data, &["value"]) {
        None if matches!(data, Json::Null) => None,
        None => Some(&[]),
        Some(Json::Arr(items)) => Some(items),
        Some(_) => None,
    }
}

fn encoded(path: &str) -> String {
    path.split('/').map(encode_uri_component).collect::<Vec<_>>().join("/")
}

/// `getNotebookDrivePath(notebook)`: the path of its folder in OneDrive.
pub fn drive_path(notebook: &Json) -> Done<Option<String>> {
    let address = text_at(notebook, &["links", "oneNoteWebUrl", "href"]);
    if address.is_empty() {
        return Ok(None);
    }
    let path = jsurl::pathname(&address).ok_or_else(|| format!("{address:?} cannot be parsed as a URL."))?;
    let path = jsurl::decode_uri_component(&path).ok_or("URI error")?;
    Ok(re!(r"Documents\/(.+)", "").find(&path).map(|found| found.group(1).to_string()))
}

/// `pageGuidFromWebUrl(webUrl)`: the last GUID in it.
fn page_guid(address: &str) -> Done<Option<String>> {
    let address = jsurl::decode_uri_component(address).ok_or("URI error")?;
    Ok(re!("[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}", "gi").all(&address).last().map(|found| address[found.start..found.end].to_ascii_lowercase()))
}

/// The section's GUID in its address.
fn section_guid(address: &str) -> Option<String> {
    re!("sourcedoc=%7B([0-9a-f-]+)%7D", "i").find(address).map(|found| found.group(1).to_ascii_lowercase())
}

/// How many notebooks are asked for their sections at a time. The TypeScript
/// asks for all of them at once.
const AT_ONCE: usize = 8;

struct Sync<'a> {
    graph: &'a Graph,
    places: &'a Places,
    email: &'a str,
}

impl Sync<'_> {
    /// `(await graphFetchRaw(path))`, if it is there and `res.ok`.
    fn ask(&self, path: &str) -> Option<Json> {
        self.graph.raw(path).ok().filter(|answer| answer.ok())?.json().ok()
    }

    /// `syncAccountCache`
    fn account(&self, filter: &Filter, out: &mut Progress) -> Done<()> {
        let dir = self.places.cache.join(cache::account_dir(self.email));
        std::fs::create_dir_all(&dir).map_err(|error| error.to_string())?;
        let db = cache::open_index(self.places).map_err(cache::message)?;
        let done = self.notebooks(&db, &dir, filter, out);
        // Nothing of the section it stopped in is in the index.
        cache::close_index(db);
        if let Some((downloaded, retagged, skipped)) = done? {
            out.log(&format!("Sync complete. {downloaded} downloaded, {retagged} retagged, {skipped} up-to-date."));
            out.emit(Event::Complete { downloaded, retagged, skipped });
        }
        Ok(())
    }

    /// The rest of it: how many sections were downloaded, only tagged, and
    /// skipped; `None` when there was nothing to do.
    fn notebooks(&self, db: &Connection, dir: &Path, filter: &Filter, out: &mut Progress) -> Done<Option<(usize, usize, usize)>> {
        let list = self.graph.settled("/me/onenote/notebooks").map_err(told)?;
        let Some(Json::Arr(all)) = at(&list, &["value"]) else { return Err("Microsoft Graph gave no list of notebooks.".into()) };
        let all: Vec<(&Json, &str)> = all.iter().map(|notebook| Ok((notebook, need(notebook, "displayName")?))).collect::<Done<_>>()?;
        let notebooks: Vec<(&Json, &str)> = all.iter().filter(|(_, name)| matches(name, &filter.notebook)).copied().collect();
        if notebooks.is_empty() {
            let text = format!("No notebook matches --notebook={}. Available: {}", filter.notebook.as_deref().unwrap_or("undefined"), all.iter().map(|(_, name)| *name).collect::<Vec<_>>().join(", "));
            out.log(&text);
            out.emit(Event::Hint { text: &text });
            return Ok(None);
        }
        if filter.notebook.as_deref().is_none_or(str::is_empty) && all.len() > 1 {
            out.emit(Event::Hint { text: &format!("{} notebooks \u{2014} limit with --notebook=<name>", all.len()) });
        }
        out.log(&format!("Found {} notebooks", notebooks.len()));
        out.emit(Event::Total { total: 0, notebooks: notebooks.len() });

        let mut sections: Vec<Work> = Vec::new();
        for some in notebooks.chunks(AT_ONCE) {
            let found: Vec<Done<Vec<Work>>> = std::thread::scope(|scope| {
                let asked: Vec<_> = some.iter().map(|(notebook, name)| scope.spawn(move || self.sections(notebook, name, dir))).collect();
                asked.into_iter().map(|thread| thread.join().unwrap_or_else(|_| Err("a notebook's sections could not be listed".into()))).collect()
            });
            for found in found {
                sections.extend(found?);
            }
        }
        sections.retain(|section| matches(&section.name, &filter.section));
        // The small ones first.
        sections.sort_by_key(|section| section.size);
        let total = sections.len();
        let within = filter.section.as_deref().filter(|section| !section.is_empty());
        if let (0, Some(within)) = (total, within) {
            let text = format!("No section matches --section={within} in the selected notebooks.");
            out.log(&text);
            out.emit(Event::Hint { text: &text });
            return Ok(None);
        }
        if within.is_none() && total > 20 {
            out.emit(Event::Hint { text: &format!("{total} sections \u{2014} limit with --section=<name>") });
        }
        out.log(&format!("{total} sections across {} notebooks", notebooks.len()));
        out.emit(Event::Total { total, notebooks: notebooks.len() });

        let (mut downloaded, mut retagged, mut skipped) = (0, 0, 0);
        for section in &sections {
            let count = Count { index: downloaded + retagged + skipped + 1, total };
            let done = match &section.from {
                From::Api(id) => self.by_page(db, section, id, count, out),
                From::Drive(path) => self.by_file(db, section, path, count, out)?,
            };
            match done {
                What::Downloaded => downloaded += 1,
                What::Retagged => retagged += 1,
                What::Skipped => skipped += 1,
            }
        }
        Ok(Some((downloaded, retagged, skipped)))
    }

    /// `listSectionFiles(notebook)`, and the notebook's directory.
    fn sections<'n>(&self, notebook: &Json, name: &'n str, account: &Path) -> Done<Vec<Work<'n>>> {
        let dir = inside(account, name)?;
        std::fs::create_dir_all(&dir).map_err(|error| error.to_string())?;
        cache::sweep(&dir);
        if let Some(folder) = drive_path(notebook)? {
            let files = self.ask(&format!("/me/drive/root:/{}:/children?$select=name,id,file,size,lastModifiedDateTime&$top=200", encoded(&folder)));
            let works: Vec<Work> = files
                .as_ref()
                .and_then(value)
                .unwrap_or_default()
                .iter()
                .filter_map(|file| {
                    let whole = at(file, &["name"])?.as_str()?;
                    Some(Work {
                        notebook: name,
                        name: whole.strip_suffix(".one")?.to_string(),
                        dir: dir.clone(),
                        last_modified: text_at(file, &["lastModifiedDateTime"]),
                        size: match at(file, &["size"]) {
                            Some(Json::Num(size)) => *size as u64,
                            _ => 0,
                        },
                        from: From::Drive(format!("{folder}/{whole}")),
                    })
                })
                .collect();
            if !works.is_empty() {
                return Ok(works);
            }
        }
        // A personal OneDrive, or a notebook somewhere else.
        let list = self.ask(&format!("/me/onenote/notebooks/{}/sections?$select=id,displayName,lastModifiedDateTime&$top=100", text_at(notebook, &["id"])));
        let api = |section: &Json| Work {
            notebook: name,
            name: at(section, &["displayName"]).map_or("unnamed".into(), Json::to_text),
            dir: dir.clone(),
            last_modified: text_at(section, &["lastModifiedDateTime"]),
            size: 0,
            from: From::Api(text_at(section, &["id"])),
        };
        Ok(list.as_ref().and_then(value).unwrap_or_default().iter().map(api).collect())
    }

    /// `syncApiOnlySection` and what is printed about it.
    fn by_page(&self, db: &Connection, work: &Work, id: &str, count: Count, out: &mut Progress) -> What {
        let (notebook, section) = (work.notebook, work.name.as_str());
        out.log(&format!("  [{}/{}] {notebook}/{section} (api-only)", count.index, count.total));
        out.emit(Event::Section { index: count.index, notebook, section, size: None });
        match self.page_by_page(db, work, id, out) {
            Ok(pages) => {
                out.emit(Event::Done { notebook, section, pages, status: Status::Ok });
                What::Downloaded
            }
            Err(message) => {
                out.log(&format!("    [failed] {section}: {message}"));
                out.emit(Event::Done { notebook, section, pages: 0, status: Status::Failed });
                What::Skipped
            }
        }
    }

    fn page_by_page(&self, db: &Connection, work: &Work, id: &str, out: &mut Progress) -> Done<usize> {
        struct Listed {
            guid: String,
            id: String,
            title: String,
            web_url: String,
            last_modified: Option<String>,
        }
        let mut pages: Vec<Listed> = Vec::new();
        let mut next = Some(format!("/me/onenote/sections/{id}/pages?$select=id,title,links,lastModifiedDateTime&$top=100"));
        while let Some(path) = next {
            let answer = self.graph.raw(&path).map_err(told)?;
            if !answer.ok() {
                break;
            }
            let data = answer.json().map_err(told)?;
            for page in value(&data).ok_or("Microsoft Graph gave no list of pages.")? {
                let (id, web_url) = (text_at(page, &["id"]), text_at(page, &["links", "oneNoteWebUrl", "href"]));
                pages.push(Listed {
                    guid: page_guid(&web_url)?.unwrap_or_else(|| id.clone()),
                    id,
                    title: text_at(page, &["title"]),
                    web_url,
                    last_modified: at(page, &["lastModifiedDateTime"]).map(Json::to_text),
                });
            }
            next = at(&data, &["@odata.nextLink"]).map(Json::to_text);
        }
        if pages.is_empty() {
            return Ok(0);
        }
        out.emit(Event::Tags { count: 0 });
        let tags = self.tags(pages.iter().map(|page| (page.guid.as_str(), page.id.as_str())), out);
        let of_section = [work.name.as_str(), work.notebook, self.email];
        let put = || -> rusqlite::Result<()> {
            let all = db.unchecked_transaction()?;
            all.execute("INSERT INTO pages_fts(pages_fts, rowid, title, body)\n       SELECT 'delete', id, title, body FROM pages WHERE section=? AND notebook=? AND account=?", of_section)?;
            all.execute("DELETE FROM pages WHERE section=? AND notebook=? AND account=?", of_section)?;
            let mut insert = all.prepare("INSERT INTO pages(section, notebook, title, body, web_url, page_guid, has_todo, has_done, tags, tag_lines, account, last_modified) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?) ON CONFLICT DO NOTHING")?;
            for page in &pages {
                let info = tags.get(&page.guid).cloned().unwrap_or_default();
                // Only what has a tag is found: the text of these pages is
                // not kept.
                let body = info.lines.iter().map(|(_, line)| line.as_slice()).collect::<Vec<_>>().join(&0x20);
                insert.execute(params![
                    work.name,
                    work.notebook,
                    page.title,
                    text(slice(&body, 0, 5000)),
                    page.web_url,
                    page.guid,
                    info.has("to-do"),
                    info.has("to-do:completed"),
                    info.column(),
                    info.lines_column(),
                    self.email,
                    page.last_modified,
                ])?;
            }
            drop(insert);
            all.execute("INSERT INTO pages_fts(rowid, title, body)\n       SELECT id, title, body FROM pages WHERE section=? AND notebook=? AND account=?", of_section)?;
            all.commit()
        };
        put().map_err(cache::message)?;
        Ok(pages.len())
    }

    /// `fetchTagsFromHtml(pages)`: a page that cannot be had is left out.
    fn tags<'p>(&self, pages: impl Iterator<Item = (&'p str, &'p str)>, out: &mut Progress) -> Tags {
        let mut tags = Tags::new();
        for (guid, id) in pages {
            let html = self.graph.raw(&format!("/me/onenote/pages/{id}/content")).ok().filter(|answer| answer.ok()).and_then(|answer| answer.text().ok());
            let Some(info) = html.map(|html| TagInfo::of(&html)).filter(|info| !info.tags.is_empty()) else { continue };
            out.log(&format!("    [tags:{}] {guid}", info.tags.join(",")));
            tags.insert(guid.to_string(), info);
        }
        tags
    }

    /// `getSectionWebUrl(drivePath)`
    fn web_url(&self, path: &str) -> String {
        let item = self.ask(&format!("/me/drive/root:/{}?$select=webUrl", encoded(path)));
        let address = item.as_ref().and_then(|item| at(item, &["webUrl"])).and_then(Json::as_str).unwrap_or("");
        address.split("&mobileredirect").next().unwrap_or("").to_string()
    }

    /// `getOneNotePagesForSection(sectionGuid)`: what there is until something
    /// goes wrong.
    fn official_pages(&self, guid: &str) -> Done<Vec<Official>> {
        let mut pages = Vec::new();
        let mut next = Some(format!("/me/onenote/sections/0-{guid}/pages?$select=id,title,links&$top=100"));
        while let Some(data) = next.and_then(|path| self.ask(&path)) {
            let Some(items) = value(&data) else { break };
            for page in items {
                let web_url = text_at(page, &["links", "oneNoteWebUrl", "href"]);
                pages.push(Official { guid: None, title: text_at(page, &["title"]), web_url, api_id: at(page, &["id"]).map(Json::to_text) });
            }
            next = at(&data, &["@odata.nextLink"]).map(Json::to_text);
        }
        for page in &mut pages {
            page.guid = page_guid(&page.web_url)?;
        }
        Ok(pages)
    }

    /// A section with a `.one` file.
    fn by_file(&self, db: &Connection, work: &Work, path: &str, count: Count, out: &mut Progress) -> Done<What> {
        let (notebook, section) = (work.notebook, work.name.as_str());
        let kept = inside(&work.dir, &format!("{section}.json"))?;
        if is_fresh(&kept, &work.last_modified) {
            cache::put_back(db, &kept, section, notebook, self.email).map_err(cache::message)?;
            let what = self.freshen(db, work, path, &count, out)?;
            out.emit(Event::Done { notebook, section, pages: 0, status: Status::Skipped });
            return Ok(what);
        }
        let size = (work.size > 0).then(|| pretty_bytes(work.size));
        let shown = size.as_ref().map(|size| format!(" ({size})")).unwrap_or_default();
        out.log(&format!("  [{}/{}] {notebook}/{section}{shown}", count.index, count.total));
        out.emit(Event::Section { index: count.index, notebook, section, size: size.as_deref() });
        let answer = self.graph.raw(&format!("/me/drive/root:/{}:/content", encoded(path))).map_err(told)?;
        if !answer.ok() {
            out.log(&format!("    [failed] {section}"));
            out.emit(Event::Done { notebook, section, pages: 0, status: Status::Failed });
            return Ok(What::Skipped);
        }
        let file = answer.bytes().map_err(told)?;
        let anchors = one::page_guids(&file);
        let found = one::pages(&file, &anchors);
        let web_url = self.web_url(path);
        let official = match section_guid(&web_url) {
            Some(guid) => self.official_pages(&guid)?,
            None => Vec::new(),
        };
        // By GUID, in the order they came, the last of each.
        let mut listed: Vec<(&str, &Official)> = Vec::new();
        for page in &official {
            let Some(guid) = page.guid.as_deref().filter(|_| !page.web_url.is_empty()) else { continue };
            match listed.iter_mut().find(|(known, _)| *known == guid) {
                Some(known) => known.1 = page,
                None => listed.push((guid, page)),
            }
        }
        if !listed.is_empty() {
            out.log(&format!("    fetching tags ({} pages)...", listed.len()));
        }
        let tags = self.tags(listed.iter().map(|(guid, page)| (*guid, page.api_id.as_deref().unwrap_or("undefined"))), out);
        let pages: Vec<Page> = found
            .into_iter()
            .map(|page| {
                let official_url = listed.iter().find(|(guid, _)| Some(*guid) == page.guid.as_deref()).map(|(_, page)| page.web_url.clone());
                Page { title: page.title, body: page.body, guid: page.guid, official_url }
            })
            .collect();

        // The file, the index, and last the sign that both are there
        // (cache.rs).
        let whole = Section {
            section,
            notebook,
            web_url: &web_url,
            pages: &pages,
            file: Some(&file),
            anchors: &anchors,
            official: &official,
            tags: Some(&tags),
            account: Some(self.email),
            last_modified: Some(&work.last_modified),
        };
        if file.len() < 50 * 1024 * 1024 {
            cache::write_whole(&kept.with_file_name(format!("{section}.one")), &file).map_err(|error| error.to_string())?;
        }
        let put = || -> rusqlite::Result<()> {
            let all = db.unchecked_transaction()?;
            cache::put_section(&all, &whole)?;
            all.commit()
        };
        put().map_err(cache::message)?;
        cache::write_whole(&kept, stored(&whole, file.len()).as_bytes()).map_err(|error| error.to_string())?;
        out.log(&format!("    [ok] {section} ({} pages)", pages.len()));
        out.emit(Event::Done { notebook, section, pages: pages.len(), status: Status::Ok });
        Ok(What::Downloaded)
    }

    /// A section that has not changed: the tags of its pages, if the index
    /// has none.
    fn freshen(&self, db: &Connection, work: &Work, path: &str, count: &Count, out: &mut Progress) -> Done<What> {
        let (notebook, section) = (work.notebook, work.name.as_str());
        let tagged: i64 = db
            .query_row("SELECT COUNT(*) as c FROM pages WHERE section=? AND notebook=? AND account IS ? AND tag_lines IS NOT NULL", [section, notebook, self.email], |row| row.get(0))
            .map_err(cache::message)?;
        if tagged > 0 {
            return Ok(What::Skipped);
        }
        let Some(guid) = section_guid(&self.web_url(path)) else { return Ok(What::Skipped) };
        let pages = self.official_pages(&guid)?;
        let pages: Vec<(&str, &str)> = pages.iter().filter_map(|page| Some((page.guid.as_deref()?, page.api_id.as_deref().unwrap_or("undefined")))).collect();
        if pages.is_empty() {
            return Ok(What::Skipped);
        }
        out.log(&format!("  [{}/{}] {notebook}/{section} (retag only)", count.index, count.total));
        out.emit(Event::Retag { index: count.index, notebook, section });
        let tags = self.tags(pages.into_iter(), out);
        if !tags.is_empty() {
            out.emit(Event::Tags { count: tags.len() });
            let put = || -> rusqlite::Result<()> {
                let all = db.unchecked_transaction()?;
                let mut update = all.prepare("UPDATE pages SET tags=?, tag_lines=?, has_todo=?, has_done=?, account=COALESCE(account, ?), last_modified=COALESCE(last_modified, ?) WHERE page_guid=? AND section=? AND notebook=? AND account IS ?")?;
                for (guid, info) in &tags {
                    update.execute(params![info.column(), info.lines_column(), info.has("to-do"), info.has("to-do:completed"), self.email, work.last_modified, guid, section, notebook, self.email])?;
                }
                drop(update);
                all.commit()
            };
            put().map_err(cache::message)?;
        }
        Ok(What::Retagged)
    }
}

enum What {
    Downloaded,
    Retagged,
    Skipped,
}

struct Count {
    index: usize,
    total: usize,
}

/// `join(dir, name)` for a name from Microsoft, which must stay in `dir`.
fn inside(dir: &Path, name: &str) -> Done<PathBuf> {
    let plain = !name.is_empty() && !name.contains('\0') && name.split('/').all(|part| !matches!(part, ".." | ""));
    if plain && !name.starts_with('/') && name != "." {
        Ok(dir.join(name))
    } else {
        Err(format!("{name:?} cannot be the name of a file"))
    }
}

/// Whether the cache has the section as it is now.
fn is_fresh(kept: &Path, last_modified: &str) -> bool {
    let Ok(bytes) = std::fs::read(kept) else { return false };
    let Ok(Json::Obj(cached)) = json::parse_any(&String::from_utf8_lossy(&bytes)) else { return false };
    match cached.get("lastModified") {
        Some(Json::Str(cached)) => !cached.is_empty() && !last_modified.is_empty() && js_compare(cached, last_modified).is_ge(),
        _ => false,
    }
}

/// `JSON.stringify(cacheData)`
fn stored(s: &Section, size: usize) -> String {
    let mut out = String::new();
    let field = |out: &mut String, name: &str, value: &str| {
        if !out.ends_with(['{', '[']) {
            out.push(',');
        }
        out.push_str(&format!("\"{name}\":"));
        json::write_string(out, value);
    };
    let long = |out: &mut String, name: &str, value: &[u16]| {
        if !out.ends_with('{') {
            out.push(',');
        }
        out.push_str(&format!("\"{name}\":"));
        json::write_units(out, value);
    };
    out.push('{');
    field(&mut out, "section", s.section);
    field(&mut out, "notebook", s.notebook);
    if let Some(account) = s.account {
        field(&mut out, "account", account);
    }
    field(&mut out, "webUrl", s.web_url);
    field(&mut out, "lastModified", s.last_modified.unwrap_or(""));
    out.push_str(",\"pages\":[");
    for (n, page) in s.pages.iter().enumerate() {
        out.push_str(if n > 0 { ",{" } else { "{" });
        long(&mut out, "title", &page.title);
        long(&mut out, "body", &page.body);
        if let Some(guid) = &page.guid {
            field(&mut out, "pageGuid", guid);
        }
        if let Some(url) = &page.official_url {
            field(&mut out, "officialUrl", url);
        }
        out.push('}');
    }
    out.push_str("],\"officialPages\":[");
    for (n, page) in s.official.iter().enumerate() {
        out.push_str(if n > 0 { ",{" } else { "{" });
        match &page.guid {
            Some(guid) => field(&mut out, "guid", guid),
            None => out.push_str("\"guid\":null"),
        }
        field(&mut out, "title", &page.title);
        field(&mut out, "webUrl", &page.web_url);
        if let Some(id) = &page.api_id {
            field(&mut out, "apiId", id);
        }
        out.push('}');
    }
    out.push_str("],\"anchors\":[");
    for (n, anchor) in s.anchors.iter().enumerate() {
        out.push_str(&format!("{}{{\"offset\":{}", if n > 0 { "," } else { "" }, anchor.offset));
        field(&mut out, "guid", &anchor.guid);
        long(&mut out, "title", &anchor.title);
        out.push('}');
    }
    out.push_str(&format!("],\"rawSize\":{size}"));
    field(&mut out, "cachedAt", &crate::time::now_iso());
    out.push('}');
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_name_from_microsoft_stays_in_its_directory() {
        let dir = Path::new("/cache/a");
        assert_eq!(inside(dir, "Work").unwrap(), Path::new("/cache/a/Work"));
        assert_eq!(inside(dir, "a/b..c").unwrap(), Path::new("/cache/a/a/b..c"));
        for name in ["", ".", "..", "../b", "a/../../b", "/etc", "a//b", "a/"] {
            assert!(inside(dir, name).is_err(), "{name}");
        }
    }

    #[test]
    fn guids_come_from_addresses() {
        let address = "https://x.example/a?sourcedoc=%7B11111111-1111-4111-8111-1111111111aB%7D&wd=target(Plan.one%7C22222222-2222-4222-8222-222222222222%2FNotes%7C33333333-3333-4333-8333-3333333333Cc%2F)";
        assert_eq!(page_guid(address).unwrap().as_deref(), Some("33333333-3333-4333-8333-3333333333cc"));
        assert_eq!(section_guid(address).as_deref(), Some("11111111-1111-4111-8111-1111111111ab"));
        assert_eq!(page_guid(""), Ok(None));
        assert!(page_guid("%zz").is_err());
        let notebook = json::parse(r#"{"links":{"oneNoteWebUrl":{"href":"https://x.example/personal/a/Documents/Note%20books/W%C3%BCrk?web=1"}}}"#).unwrap();
        assert_eq!(drive_path(&notebook).unwrap().as_deref(), Some("Note books/W\u{fc}rk"));
    }
}
