//! `onenote export` (src/export.ts) of a page or a section.
//!
//! On Linux and macOS: the paths, and the date in the front matter, are
//! worked out the way of these systems. A notebook or a section group is
//! left to the JavaScript, as is a section in which a page fails: what the
//! TypeScript has written by then depends on which request was faster. Files
//! written before that are written again by it.

use std::collections::HashSet;

use crate::console::Console;
use crate::graph::{Fail, Res};
use crate::json::{js_trim, Json};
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
        let segments = reference.split('/').filter(|s| !s.is_empty()).count();
        if segments == 1 {
            // A notebook, or nothing.
            return Err(Fail::HandBack);
        }
        let found = session.by_path(reference)?;
        if let Some(id) = found.page_id.filter(|id| !id.is_empty()) {
            return Ok(Node::Page(found.api_base, Page { id, title: text_or(found.page_title.as_ref(), "")?, web_url: None }));
        }
        let id = found.section_id.filter(|id| !id.is_empty()).ok_or(HandBack)?;
        return Ok(Node::Section { base: found.api_base, id, title: text_or(found.section_name.as_ref(), "")? });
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
        if truthy(&parsed.notebook_name).is_some() {
            return Err(Fail::HandBack);
        }
    }
    if let Some(guid) = truthy(&parsed.section_guid) {
        let title = parsed.section_name.clone().or(parsed.file_name.clone()).unwrap_or_else(|| "Section".into());
        return Ok(Node::Section { base: "/me".into(), id: format!("0-{guid}"), title });
    }
    if parsed.notebook_id.is_some() {
        return Err(Fail::HandBack);
    }
    Err(Fail::Error(format!("Could not resolve '{reference}' to a notebook, section, or page.")))
}

/// `sanitizeFilename(title)`
fn file_name(title: &str) -> String {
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
        "untitled".into()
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
    /// `--assets-dir`
    assets: Option<String>,
    asset_dirs: Vec<String>,
    console: &'a mut Console,
    session: &'a mut Session,
}

impl Export<'_> {
    /// `writePageFile`, with the page's HTML at hand.
    fn write_page(&mut self, page: &Page, html: &str, file: &str, section: Option<&str>) -> Res<()> {
        let dir = paths::dirname(file).to_string();
        let asset_dir = self.assets.clone().unwrap_or_else(|| paths::join(&dir, "assets"));
        let assets = Assets { dir: Some(asset_dir.clone()), link_base: Some(dir.clone()) };
        let today = today()?;
        let matter: Vec<(&str, &str)> = [("title", Some(page.title.as_str())), ("source", page.web_url.as_deref()), ("section", section), ("exported", Some(today.as_str()))]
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
        std::fs::create_dir_all(&dir).map_err(|_| HandBack)?;
        std::fs::write(file, body).map_err(|_| HandBack)?;
        if !self.asset_dirs.contains(&asset_dir) {
            self.asset_dirs.push(asset_dir);
        }
        let line = self.console.dim(&format!("  {file}"));
        self.console.error(&line)?;
        Ok(())
    }

    /// `exportSection`: how many pages there were.
    fn write_section(&mut self, base: &str, id: &str, title: &str, dir: &str) -> Res<usize> {
        // graphListAll
        let mut pages = Vec::new();
        let mut next = Some(format!("{base}/onenote/sections/{id}/pages?$select=id,title,links&$top=100&$orderby=order"));
        while let Some(path) = next.take() {
            let data = self.session.graph.get(&path)?;
            match data.prop_nullish("value").map_err(|_| HandBack)? {
                None => {}
                Some(Json::Arr(items)) => {
                    for item in items {
                        pages.push(Page {
                            id: id_of(item)?,
                            title: text_or(item.prop("title").map_err(|_| HandBack)?, "")?,
                            web_url: address(web_url_of(item)?)?,
                        });
                    }
                }
                Some(_) => return Err(Fail::HandBack),
            }
            next = match data.prop_nullish("@odata.nextLink").map_err(|_| HandBack)? {
                None => None,
                Some(Json::Str(link)) if link.is_empty() => None,
                Some(Json::Str(link)) => Some(link.clone()),
                Some(_) => return Err(Fail::HandBack),
            };
        }
        let line = self.console.dim(&format!("{title}: {} page(s) -> {dir}", pages.len()));
        self.console.error(&line)?;
        std::fs::create_dir_all(dir).map_err(|_| HandBack)?;
        let mut used = HashSet::new();
        let ext = if self.html { ".html" } else { ".md" };
        let files: Vec<String> = pages.iter().map(|page| paths::join(dir, &unique_name(&file_name(&page.title), &mut used, ext))).collect();
        // Five at a time, as there; written in the section's order.
        for (pages, files) in pages.chunks(5).zip(files.chunks(5)) {
            let graph = &self.session.graph;
            let htmls: Vec<Res<String>> = std::thread::scope(|scope| {
                let running: Vec<_> = pages.iter().map(|page| scope.spawn(move || graph.text(&content_path(base, &page.id)))).collect();
                running.into_iter().map(|thread| thread.join().unwrap_or(Err(Fail::HandBack))).collect()
            });
            for ((page, file), html) in pages.iter().zip(files).zip(htmls) {
                let written = html.and_then(|html| self.write_page(page, &html, file, Some(title)));
                written.map_err(|_| HandBack)?;
            }
        }
        Ok(pages.len())
    }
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
    today()?;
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
    let mut export = Export { html, assets, asset_dirs: Vec::new(), console, session };
    let kind = if html { "HTML" } else { "MD" };
    match node {
        Node::Page(base, mut page) => {
            let file = if as_file { out } else { paths::join(&out, &format!("{}.{}", file_name(&page.title), kind.to_lowercase())) };
            if page.web_url.is_none() && is_web_address(reference) {
                page.web_url = Some(reference.to_string());
            }
            let text = export.session.graph.text(&content_path(&base, &page.id))?;
            export.write_page(&page, &text, &file, None)?;
            let count = count_files(&export.asset_dirs)?;
            console.log(&console.green(&format!("Exported {kind}: {file}")));
            console.log(&console.dim(&format!("Title: {}", page.title)));
            console.log(&console.dim(&format!("Media: {count} file(s)")));
        }
        Node::Section { base, id, title } => {
            let pages = export.write_section(&base, &id, &title, &out)?;
            let count = count_files(&export.asset_dirs)?;
            console.log(&console.green(&format!("Exported section \"{title}\" \u{2192} {out}")));
            console.log(&console.dim(&format!("Pages: {pages} {kind} file(s)")));
            console.log(&console.dim(&format!("Media: {count} file(s)")));
        }
    }
    Ok(())
}

/// `sumAssets(dirs)`: the files in them, none for one that is not there.
fn count_files(dirs: &[String]) -> Result<usize, HandBack> {
    let mut count = 0;
    for dir in dirs {
        let entries = match std::fs::read_dir(dir) {
            Ok(entries) => entries,
            Err(err) if err.kind() == std::io::ErrorKind::NotFound => continue,
            Err(_) => return Err(HandBack),
        };
        for entry in entries {
            count += usize::from(entry.and_then(|entry| entry.file_type()).map_err(|_| HandBack)?.is_file());
        }
    }
    Ok(count)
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
