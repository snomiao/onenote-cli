//! `onenote export` (src/export.ts) of a page, a section or a notebook with
//! the section groups in it.
//!
//! On Linux and macOS: the paths, and the date in the front matter, are
//! worked out the way of these systems.
//!
//! A single page can go to the JavaScript until it is written. For anything
//! larger that ends once it is known what to export (`Session::begin`): the
//! lines come as the files do, and whatever goes wrong from then on is said
//! here, because the JavaScript would begin the whole export again. The
//! pages are fetched five at a time and written in the section's order; when
//! one fails, the others of the five are written before the command ends.
//! (The TypeScript writes them as they come, and which it still gets to
//! after an error depends on which request was faster.)

use std::collections::HashSet;
use std::io::{Error, ErrorKind};

use crate::console::Console;
use crate::graph::{Fail, Graph, Res};
use crate::json::{js_trim, Json};
use crate::jsurl;
use crate::paths;
use crate::read::text_or;
use crate::refs::{id_of, is_web_address, name_of, parse_onenote_url, truthy, web_url_of, Session};
use crate::regex::re;
use crate::render::{self, encode_uri_component, escape_attribute, Assets};
use crate::HandBack;

struct Page {
    id: String,
    title: String,
    web_url: Option<String>,
}

enum Node {
    Page(String, Page),
    Section { base: String, id: String, title: String },
    Notebook(Container),
}

/// A notebook or a section group.
struct Container {
    group: bool,
    base: String,
    id: String,
    title: String,
    /// Its folder in OneDrive, where that is known (of a notebook only).
    folder: Option<String>,
}

/// What a container has in it: sections and section groups, as id and name.
type Children = Vec<(String, String)>;

/// Where the lines about a page say it is from.
#[derive(Clone, Copy, Default)]
struct Crumbs<'a> {
    notebook: Option<&'a str>,
    section: Option<&'a str>,
}

/// `YYYY-MM-DD` in local time.
#[cfg(any(target_os = "linux", target_os = "macos"))]
fn today() -> Result<String, HandBack> {
    crate::time::local_day()
}

#[cfg(not(any(target_os = "linux", target_os = "macos")))]
fn today() -> Result<String, HandBack> {
    Err(HandBack)
}

/// `value ?? undefined` for an address that is text.
fn address(value: Option<Json>) -> Result<Option<String>, HandBack> {
    match value {
        None => Ok(None),
        Some(Json::Str(url)) => Ok(Some(url)),
        Some(_) => Err(HandBack),
    }
}

/// `resolveExportNode(ref)`
fn resolve(reference: &str, session: &mut Session) -> Res<Node> {
    if !is_web_address(reference) {
        if !reference.contains('/') && reference.contains('!') {
            let found = session.page(reference)?;
            let page = Page { id: found.id, title: text_or(found.name.as_ref(), "")?, web_url: None };
            return Ok(Node::Page(found.api_base, page));
        }
        let found = session.by_path(reference)?;
        if let Some(id) = found.page_id.filter(|id| !id.is_empty()) {
            return Ok(Node::Page(found.api_base, Page { id, title: text_or(found.page_title.as_ref(), "")?, web_url: None }));
        }
        if let Some(id) = found.section_id.filter(|id| !id.is_empty()) {
            return Ok(Node::Section { base: found.api_base, id, title: text_or(found.section_name.as_ref(), "")? });
        }
        let id = found.notebook_id.filter(|id| !id.is_empty()).ok_or(HandBack)?;
        return notebook(session, found.api_base, id, text_or(found.notebook_name.as_ref(), "")?);
    }
    let parsed = parse_onenote_url(reference)?;
    // Its errors are caught.
    let detail = |session: &Session, path: &str| match session.graph.get(path) {
        Ok(Json::Null) | Err(Fail::Error(_) | Fail::Status { .. }) => Ok(None),
        Ok(item) => Ok(Some(item)),
        Err(fail) => Err(fail),
    };
    if let Some(site_ref) = truthy(&parsed.site_ref) {
        let base = format!("/sites/{}", session.graph.site_id(site_ref)?);
        if let Some(id) = parsed.graph_page_id {
            let mut page = Page { title: String::new(), web_url: None, id };
            if let Some(item) = detail(session, &format!("{base}/onenote/pages/{}?$select=id,title,links", encode_uri_component(&page.id)))? {
                page.title = text_or(item.prop("title").ok().flatten(), "")?;
                page.web_url = address(web_url_of(&item)?)?;
            }
            return Ok(Node::Page(base, page));
        }
        if let Some(id) = parsed.graph_section_id {
            let title = parsed.section_name.unwrap_or_else(|| "Section".into());
            let title = match detail(session, &format!("{base}/onenote/sections/{id}?$select=displayName"))? {
                Some(item) => text_or(item.prop("displayName").ok().flatten(), &title)?,
                None => title,
            };
            return Ok(Node::Section { base, id, title });
        }
        if let Some(name) = truthy(&parsed.section_name) {
            let site_id = &base["/sites/".len()..];
            if let Some(section) = session.sharepoint_section(site_id, name, parsed.section_guid.as_deref())? {
                let Some(Json::Str(title)) = name_of(&section)? else { return Err(Fail::HandBack) };
                return Ok(Node::Section { id: id_of(&section)?, base, title });
            }
        }
        if let Some(name) = truthy(&parsed.notebook_name) {
            if let Some(found) = session.sharepoint_notebook(&base["/sites/".len()..], name)? {
                let title = text_or(found.name.as_ref(), "")?;
                return notebook(session, base, found.id, title);
            }
        }
    }
    if let Some(guid) = truthy(&parsed.section_guid) {
        let title = parsed.section_name.clone().or(parsed.file_name.clone()).unwrap_or_else(|| "Section".into());
        return Ok(Node::Section { base: "/me".into(), id: format!("0-{guid}"), title });
    }
    if let Some(id) = parsed.notebook_id.filter(|id| !id.is_empty()) {
        return notebook(session, "/me".into(), id, parsed.notebook_name.unwrap_or_else(|| "Notebook".into()));
    }
    Err(Fail::Error(format!("Could not resolve '{reference}' to a notebook, section, or page.")))
}

/// A notebook with its folder (`notebookDrivePath`), which is looked up
/// whether it is needed or not. Every error of that is caught.
fn notebook(session: &Session, base: String, id: String, title: String) -> Res<Node> {
    let folder = match session.graph.get(&format!("{base}/onenote/notebooks/{id}")) {
        Ok(found) => drive_path(&found),
        Err(Fail::Error(_) | Fail::Status { .. }) => None,
        Err(fail) => return Err(fail),
    };
    Ok(Node::Notebook(Container { group: false, base, id, title, folder }))
}

#[cfg(any(target_os = "linux", target_os = "macos"))]
fn drive_path(notebook: &Json) -> Option<String> {
    crate::sync::drive_path(notebook).ok().flatten()
}

#[cfg(not(any(target_os = "linux", target_os = "macos")))]
fn drive_path(_notebook: &Json) -> Option<String> {
    None
}

/// `sourcedocGuidFromUrl(url)`
fn sourcedoc_guid(url: &str) -> Res<Option<String>> {
    let url = jsurl::decode_uri_component(url).ok_or_else(|| Fail::Error("URI error".into()))?;
    let found = re!(r"sourcedoc=\{?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\}?", "i").find(&url).map(|found| found.group(1).to_ascii_lowercase());
    Ok(found)
}

/// Whether Graph refuses to list a library because there is too much in it.
fn too_large(fail: &Fail) -> bool {
    matches!(fail, Fail::Status { status: 403, .. }) && fail.message().is_some_and(|message| re!(r"5,?000 OneNote items|document librar", "i").test(&message))
}

/// The message node gives for a file system error.
fn told(error: &Error, call: &str, path: &str) -> Fail {
    let (code, text) = match error.kind() {
        ErrorKind::NotFound => ("ENOENT", "no such file or directory"),
        ErrorKind::PermissionDenied if error.raw_os_error() == Some(1) => ("EPERM", "operation not permitted"),
        ErrorKind::PermissionDenied => ("EACCES", "permission denied"),
        ErrorKind::NotADirectory => ("ENOTDIR", "not a directory"),
        ErrorKind::IsADirectory => ("EISDIR", "illegal operation on a directory"),
        ErrorKind::AlreadyExists => ("EEXIST", "file already exists"),
        ErrorKind::StorageFull => return Fail::Error("ENOSPC: no space left on device, write".into()),
        ErrorKind::ReadOnlyFilesystem => ("EROFS", "read-only file system"),
        ErrorKind::InvalidFilename => ("ENAMETOOLONG", "name too long"),
        _ => return Fail::Error(format!("{error}, {call} '{path}'")),
    };
    Fail::Error(format!("{code}: {text}, {call} '{path}'"))
}

fn make_dir(dir: &str) -> Res<()> {
    std::fs::create_dir_all(dir).map_err(|error| told(&error, "mkdir", dir))
}

/// `sanitizeFilename(title)`
fn file_name(title: &str) -> String {
    file_name_or(title, "untitled")
}

/// `sanitizeFilename(title, fallback)`
fn file_name_or(title: &str, otherwise: &str) -> String {
    let name = re!(r"[\u0000-\u001f\u007f]", "g").put(title, " ");
    let name = re!(r#"[/\\:*?"<>|]"#, "g").put(&name, "-");
    let name = re!(r"\s+", "g").put(&name, " ");
    let without_dots = |name: &str| name.trim_end_matches(['.', ' ']).to_string();
    let mut name = without_dots(js_trim(&name).trim_start_matches('.'));
    if name.len() > 180 {
        let mut end = 180;
        while !name.is_char_boundary(end) {
            end -= 1;
        }
        name = without_dots(js_trim(&name[..end]));
    }
    if re!(r"^(con|prn|aux|nul|com[1-9]|lpt[1-9])$", "i").test(&name) {
        name = format!("_{name}");
    }
    if name.is_empty() {
        otherwise.into()
    } else {
        name
    }
}

/// `uniqueName(base, used, ext)`
fn unique_name(base: &str, used: &mut HashSet<String>, ext: &str) -> String {
    let mut n = 1;
    loop {
        let name = if n == 1 { format!("{base}{ext}") } else { format!("{base} ({n}){ext}") };
        if used.insert(name.to_lowercase()) {
            return name;
        }
        n += 1;
    }
}

struct Export<'a> {
    html: bool,
    /// The day it began: for a day that cannot be told any more.
    today: String,
    pages: usize,
    /// `--assets-dir`
    assets: Option<String>,
    asset_dirs: Vec<String>,
    console: &'a mut Console,
    session: &'a mut Session,
}

impl Export<'_> {
    /// `writePageFile`, with the page's HTML at hand.
    fn write_page(&mut self, page: &Page, html: &str, file: &str, crumbs: Crumbs) -> Res<()> {
        let dir = paths::dirname(file).to_string();
        let asset_dir = self.assets.clone().unwrap_or_else(|| paths::join(&dir, "assets"));
        let assets = Assets { dir: Some(asset_dir.clone()), link_base: Some(dir.clone()) };
        let today = today().unwrap_or_else(|_| self.today.clone());
        let matter: Vec<(&str, &str)> = [("title", Some(page.title.as_str())), ("source", page.web_url.as_deref()), ("notebook", crumbs.notebook), ("section", crumbs.section), ("exported", Some(today.as_str()))]
            .into_iter()
            .filter_map(|(key, value)| value.filter(|value| !value.is_empty()).map(|value| (key, value)))
            .collect();
        let body = if self.html {
            with_meta(&render::html(html, &assets, self.session)?, &matter)
        } else {
            let markdown = render::markdown(html, Some(&assets), self.session)?;
            let quoted: Vec<String> = matter.iter().map(|(key, value)| format!("{key}: \"{}\"", value.replace('\\', "\\\\").replace('"', "\\\"").replace('\n', " "))).collect();
            let heading = if page.title.is_empty() { String::new() } else { format!("# {}\n\n", page.title) };
            format!("---\n{}\n---\n\n{heading}{markdown}\n", quoted.join("\n"))
        };
        // (A single page can still go to the JavaScript.)
        let begun = self.session.graph.begun();
        let done = make_dir(&dir).and_then(|()| std::fs::write(file, body).map_err(|error| told(&error, "open", file)));
        done.map_err(|fail| if begun { fail } else { Fail::HandBack })?;
        self.pages += 1;
        if !self.asset_dirs.contains(&asset_dir) {
            self.asset_dirs.push(asset_dir);
        }
        let line = self.console.dim(&format!("  {file}"));
        self.console.error(&line)?;
        Ok(())
    }

    /// A line about how it goes.
    fn say(&mut self, text: &str) -> Res<()> {
        let line = self.console.dim(text);
        Ok(self.console.error(&line)?)
    }

    /// `exportSection`: the pages of a section, by the section's id. In a
    /// folder of OneDrive (`by_guid`) they are asked for as they come.
    fn write_section(&mut self, base: &str, id: &str, by_guid: bool, dir: &str, crumbs: Crumbs) -> Res<()> {
        let order = if by_guid { "" } else { "&$orderby=order" };
        let mut pages = Vec::new();
        for item in list_all(&self.session.graph, &format!("{base}/onenote/sections/{id}/pages?$select=id,title,links&$top=100{order}"))? {
            pages.push(Page { id: text_of(&item, "id")?, title: name(&item, "title")?, web_url: address(web_url_of(&item).unwrap_or(None)).unwrap_or(None) });
        }
        self.say(&format!("{}: {} page(s) -> {dir}", crumbs.section.unwrap_or("section"), pages.len()))?;
        make_dir(dir)?;
        let mut used = HashSet::new();
        let ext = if self.html { ".html" } else { ".md" };
        let files: Vec<String> = pages.iter().map(|page| paths::join(dir, &unique_name(&file_name(&page.title), &mut used, ext))).collect();
        for (pages, files) in pages.chunks(5).zip(files.chunks(5)) {
            let graph = &self.session.graph;
            let htmls: Vec<Res<String>> = std::thread::scope(|scope| {
                let running: Vec<_> = pages.iter().map(|page| scope.spawn(move || graph.text(&content_path(base, &page.id)))).collect();
                running.into_iter().map(|thread| thread.join().unwrap_or(Err(Fail::HandBack))).collect()
            });
            let mut failed = None;
            for ((page, file), html) in pages.iter().zip(files).zip(htmls) {
                if let Err(fail) = html.and_then(|html| self.write_page(page, &html, file, crumbs)) {
                    failed.get_or_insert(fail);
                }
            }
            if let Some(fail) = failed {
                return Err(fail);
            }
        }
        Ok(())
    }

    /// `exportContainer`
    fn write_container(&mut self, container: &Container, dir: &str, crumbs: Crumbs) -> Res<()> {
        let Container { group, base, id, title, folder } = container;
        let (kind, collection) = if *group { ("sectionGroup", "sectionGroups") } else { ("notebook", "notebooks") };
        let crumbs = if *group { crumbs } else { Crumbs { notebook: Some(title), ..crumbs } };
        make_dir(dir)?;
        let graph = &self.session.graph;
        let list = |children: &str| children_of(graph, &format!("{base}/onenote/{collection}/{id}/{children}?$select=id,displayName&$top=100"));
        // Side by side, as there.
        let (sections, groups) = std::thread::scope(|scope| {
            let groups = scope.spawn(|| list("sectionGroups"));
            (list("sections"), groups.join().unwrap_or(Err(Fail::HandBack)))
        });
        let (sections, groups) = match sections.and_then(|sections| Ok((sections, groups?))) {
            Ok(children) => children,
            Err(fail) if too_large(&fail) => {
                let Some(folder) = folder else {
                    return Err(Fail::Error(format!(
                        "Cannot enumerate the {kind} \"{title}\": this OneDrive library exceeds the Graph API's 5,000-OneNote-item limit and its OneDrive path could not be resolved. Export sections individually instead \u{2014} pass a section URL or path to 'onenote export'."
                    )));
                };
                self.say(&format!("(library exceeds Graph 5,000-item limit \u{2014} enumerating \"{title}\" via OneDrive)"))?;
                return self.write_folder(folder, dir, crumbs);
            }
            Err(fail) => return Err(fail),
        };
        let mut used = HashSet::new();
        for (id, name) in &sections {
            let dir = paths::join(dir, &unique_name(&file_name_or(name, "section"), &mut used, ""));
            self.write_section(base, id, false, &dir, Crumbs { section: Some(name), ..crumbs })?;
        }
        for (id, name) in groups {
            let dir = paths::join(dir, &unique_name(&file_name_or(&name, "group"), &mut used, ""));
            self.write_container(&Container { group: true, base: base.clone(), id, title: name, folder: None }, &dir, crumbs)?;
        }
        Ok(())
    }

    /// `exportContainerViaDrive`: the same from the folder in OneDrive, which
    /// Graph lists however much there is in it.
    fn write_folder(&mut self, folder: &str, dir: &str, crumbs: Crumbs) -> Res<()> {
        let encoded: Vec<String> = folder.split('/').map(encode_uri_component).collect();
        let items = list_all(&self.session.graph, &format!("/me/drive/root:/{}:/children?$select=name,file,folder,webUrl&$top=200", encoded.join("/")))?;
        let (mut sections, mut groups) = (Vec::new(), Vec::new());
        for item in &items {
            let name = name(item, "name")?;
            let has = |key: &str| item.prop(key).ok().flatten().is_some_and(Json::truthy);
            if has("folder") {
                // OneNote's own folders.
                if !re!("^OneNote_", "i").test(&name) && name != "deletePending" {
                    groups.push(name);
                }
            } else if has("file") && re!(r"\.one$", "i").test(&name) {
                let url = item.prop("webUrl").ok().flatten().and_then(Json::as_str).unwrap_or("");
                if let Some(guid) = sourcedoc_guid(url)? {
                    sections.push((guid, name[..name.len() - ".one".len()].to_string()));
                }
            }
        }
        make_dir(dir)?;
        let mut used = HashSet::new();
        for (guid, name) in &sections {
            let dir = paths::join(dir, &unique_name(&file_name_or(name, "section"), &mut used, ""));
            self.write_section("/me", &format!("0-{guid}"), true, &dir, Crumbs { section: Some(name), ..crumbs })?;
        }
        for name in &groups {
            let dir = paths::join(dir, &unique_name(&file_name_or(name, "group"), &mut used, ""));
            self.write_folder(&format!("{folder}/{name}"), &dir, crumbs)?;
        }
        Ok(())
    }
}

/// An answer that is not what Graph gives. (The TypeScript goes on with
/// `undefined`, or fails with a TypeError.)
fn odd(what: &str) -> Fail {
    Fail::Error(format!("Microsoft Graph gave an answer that cannot be used: {what}."))
}

/// `graphListAll(path)`
fn list_all(graph: &Graph, path: &str) -> Res<Vec<Json>> {
    let mut items = Vec::new();
    let mut next = Some(path.to_string());
    while let Some(path) = next.take() {
        let data = graph.get(&path)?;
        match data.prop_nullish("value").map_err(|_| odd("null in place of a list"))? {
            None => {}
            Some(Json::Arr(more)) => items.extend(more.iter().cloned()),
            Some(_) => return Err(odd("a list that is none")),
        }
        next = match data.prop_nullish("@odata.nextLink").ok().flatten() {
            None => None,
            Some(Json::Str(link)) => Some(link.clone()).filter(|link| !link.is_empty()),
            Some(_) => return Err(odd("a next page that is no address")),
        };
    }
    Ok(items)
}

fn text_of(item: &Json, key: &str) -> Res<String> {
    item.prop(key).ok().flatten().and_then(Json::as_str).map(str::to_string).ok_or_else(|| odd(&format!("an item without {key}")))
}

/// `item[key] ?? ""`
fn name(item: &Json, key: &str) -> Res<String> {
    let value = item.prop_nullish(key).map_err(|_| odd("null in a list"))?;
    value.map_or(Ok(String::new()), |value| value.as_str().map(str::to_string).ok_or_else(|| odd(&format!("a {key} that is not text"))))
}

/// `listChildSections` and `listChildSectionGroups`
fn children_of(graph: &Graph, path: &str) -> Res<Children> {
    list_all(graph, path)?.iter().map(|item| Ok((text_of(item, "id")?, name(item, "displayName")?))).collect()
}

/// `fetchPageHtml`
fn content_path(base: &str, id: &str) -> String {
    format!("{base}/onenote/pages/{}/content", encode_uri_component(id))
}

/// `htmlWithMeta(html, matter)`; there is always a date in it.
fn with_meta(html: &str, matter: &[(&str, &str)]) -> String {
    let metas: Vec<String> = matter.iter().map(|(key, value)| format!("<meta name=\"onenote-{key}\" content=\"{}\" />", escape_attribute(value))).collect();
    let metas = metas.join("\n\t\t");
    let head = re!(r"<head\b[^>]*>", "i");
    if head.test(html) {
        head.replace_first(html, |m| format!("{}\n\t\t{metas}", m.group(0)))
    } else {
        format!("<head>\n\t\t{metas}\n\t</head>\n{html}")
    }
}

/// The command: `format` is `--format`, `md` or `html`.
pub fn run(reference: &str, output: &str, assets_dir: Option<&str>, format: Option<&str>, session: &mut Session, console: &mut Console) -> Res<()> {
    if cfg!(windows) {
        return Err(Fail::HandBack);
    }
    // Where the date is left to the JavaScript, the rest is not begun.
    let day = today()?;
    let node = resolve(reference, session)?;
    let place = |path: &str| -> Result<String, HandBack> {
        let today = if re!(r"\[date\]", "gi").test(path) { today()? } else { String::new() };
        paths::resolve(&re!(r"\[date\]", "gi").put(path, &today))
    };
    let out = place(output)?;
    let assets = assets_dir.filter(|dir| !dir.is_empty()).map(place).transpose()?;
    let ext = paths::extname(&out).to_lowercase();
    let as_file = matches!(node, Node::Page(..)) && matches!(ext.as_str(), ".md" | ".markdown" | ".html" | ".htm");
    let html = match format.filter(|format| !format.is_empty()) {
        Some(format) => format == "html",
        None => as_file && matches!(ext.as_str(), ".html" | ".htm"),
    };
    if !matches!(node, Node::Page(..)) {
        session.begin(console)?;
    }
    let mut export = Export { html, today: day, pages: 0, assets, asset_dirs: Vec::new(), console, session };
    let kind = if html { "HTML" } else { "MD" };
    let (what, title) = match node {
        Node::Page(base, mut page) => {
            let file = if as_file { out } else { paths::join(&out, &format!("{}.{}", file_name(&page.title), kind.to_lowercase())) };
            if page.web_url.is_none() && is_web_address(reference) {
                page.web_url = Some(reference.to_string());
            }
            let text = export.session.graph.text(&content_path(&base, &page.id))?;
            export.write_page(&page, &text, &file, Crumbs::default())?;
            let count = count_files(&export.asset_dirs);
            console.log(&console.green(&format!("Exported {kind}: {file}")));
            console.log(&console.dim(&format!("Title: {}", page.title)));
            console.log(&console.dim(&format!("Media: {count} file(s)")));
            return Ok(());
        }
        Node::Section { base, id, title } => (export.write_section(&base, &id, false, &out, Crumbs { section: Some(&title), notebook: None }).map(|()| "section"), title),
        Node::Notebook(notebook) => (export.write_container(&notebook, &out, Crumbs::default()).map(|()| "notebook"), notebook.title),
    };
    let what = what.map_err(|fail| if fail == Fail::HandBack { Fail::Error(format!("The export of \"{title}\" stopped at something that cannot be worked out here.")) } else { fail })?;
    let (pages, count) = (export.pages, count_files(&export.asset_dirs));
    console.log(&console.green(&format!("Exported {what} \"{title}\" \u{2192} {out}")));
    console.log(&console.dim(&format!("Pages: {pages} {kind} file(s)")));
    console.log(&console.dim(&format!("Media: {count} file(s)")));
    Ok(())
}

/// `sumAssets(dirs)`: the files in them, none for one that cannot be read.
fn count_files(dirs: &[String]) -> usize {
    let files = |dir: &String| std::fs::read_dir(dir).map_or(0, |entries| entries.flatten().filter(|entry| entry.file_type().is_ok_and(|kind| kind.is_file())).count());
    dirs.iter().map(files).sum()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn titles_as_file_names() {
        for (title, name) in [
            ("Retro", "Retro"),
            ("a/b:c*d", "a-b-c-d"),
            ("..hidden. ", "hidden"),
            ("  a\n\tb  ", "a b"),
            ("CON", "_CON"),
            ("com1.x", "com1.x"),
            ("", "untitled"),
            ("...", "untitled"),
            ("\u{e9} \u{1f600}", "\u{e9} \u{1f600}"),
        ] {
            assert_eq!(file_name(title), name, "{title:?}");
        }
        // 180 bytes: 60 characters of three.
        assert_eq!(file_name(&"\u{3042}".repeat(70)), "\u{3042}".repeat(60));
        let mut used = HashSet::new();
        let names: Vec<String> = ["A", "a", "A"].iter().map(|name| unique_name(name, &mut used, ".md")).collect();
        assert_eq!(names, ["A.md", "a (2).md", "A (3).md"]);
    }
}
