//! `readOneNoteUrl` (src/graph.ts): a page as Markdown, the pages of a
//! section or the sections of a notebook, from a path, a Graph id or an
//! address. The requests are the TypeScript's, in its order.

use crate::graph::{Fail, Res};
use crate::json::Json;
use crate::jsurl;
use crate::refs::{id_of, is_web_address, looks_like_graph_id, name_of, parse_onenote_url, template, truthy, web_url_of, Kind, Parsed, Session};
use crate::render::{self, encode_uri_component, Assets};
use crate::HandBack;

pub struct Read {
    /// `type === "page"`
    pub page: bool,
    pub title: String,
    pub content: String,
    pub html: Option<String>,
    pub breadcrumb: Option<String>,
}

/// A name or title that is printed: `otherwise` for undefined and null.
pub fn text_or(value: Option<&Json>, otherwise: &str) -> Result<String, HandBack> {
    match value {
        None | Some(Json::Null) => Ok(otherwise.to_string()),
        Some(Json::Str(text)) => Ok(text.clone()),
        Some(_) => Err(HandBack),
    }
}

/// `1. <title>` and so on.
fn numbered(titles: &[String]) -> String {
    titles.iter().enumerate().map(|(i, title)| format!("{}. {title}", i + 1)).collect::<Vec<_>>().join("\n")
}

fn titles(items: &[Json], keys: &[&str]) -> Result<Vec<String>, HandBack> {
    let title = |item: &Json| {
        for key in keys {
            if let Some(value) = item.prop_nullish(key).map_err(|_| HandBack)? {
                return value.to_js_string().ok_or(HandBack);
            }
        }
        Ok("(untitled)".to_string())
    };
    items.iter().map(title).collect()
}

/// Whether the TypeScript catches the error and tries another way (or makes
/// do without): any error of Graph. What this binary does not reproduce, and
/// the end of the program without a client id, is not caught.
fn caught<T>(result: Res<T>) -> Res<Option<T>> {
    match result {
        Ok(value) => Ok(Some(value)),
        Err(Fail::Error(_) | Fail::Status { .. }) => Ok(None),
        Err(fail) => Err(fail),
    }
}

/// `result` where a 404 is caught. (The codes of the "5000 items" errors,
/// which are caught as well, are handed back by graph.rs.)
fn unless_missing<T>(result: Res<Option<T>>) -> Res<Option<T>> {
    match result {
        Err(Fail::Status { status: 404, .. }) => Ok(None),
        other => other,
    }
}

struct Reader<'a> {
    session: &'a mut Session,
    assets: Option<Assets>,
}

impl Reader<'_> {
    /// A page, from the path of its content below the Graph address.
    fn page(&mut self, path: &str, title: impl FnOnce(&mut Session) -> Res<String>) -> Res<Read> {
        let html = self.session.graph.text(path)?;
        let title = title(self.session)?;
        let content = render::markdown(&html, self.assets.as_ref(), self.session)?;
        Ok(Read { page: true, title, content, html: Some(html), breadcrumb: None })
    }

    fn section(&mut self, title: String, shown: &str, path: &str) -> Res<Read> {
        let pages = self.session.list(path)?.unwrap_or_default();
        Ok(Read { page: false, title, content: format!("{shown} ({} pages)\n\n{}", pages.len(), numbered(&titles(&pages, &["title"])?)), html: None, breadcrumb: None })
    }

    fn by_path(&mut self, path: &str) -> Res<Read> {
        let found = self.session.by_path(path)?;
        let filled = |id: &Option<String>| id.clone().filter(|id| !id.is_empty());
        if let Some(page) = filled(&found.page_id) {
            let title = text_or(found.page_title.as_ref(), "(untitled)")?;
            let mut crumbs = Vec::new();
            for name in [&found.notebook_name, &found.section_name, &found.page_title] {
                crumbs.push(text_or(name.as_ref(), "")?);
            }
            crumbs.retain(|crumb| !crumb.is_empty());
            let mut read = self.page(&format!("{}/onenote/pages/{page}/content", found.api_base), |_| Ok(title))?;
            read.breadcrumb = (crumbs.len() > 1).then(|| crumbs.join(" / "));
            return Ok(read);
        }
        if let Some(section) = filled(&found.section_id) {
            let name = found.section_name.as_ref();
            return self.section(text_or(name, "Section")?, &template(name)?, &format!("{}/onenote/sections/{section}/pages?$select=id,title&$top=100", found.api_base));
        }
        let name = found.notebook_name.as_ref();
        let sections = self.session.sections(Some(path))?.ok_or(HandBack)?;
        let tree = numbered(&titles(&sections, &["displayName"])?);
        Ok(Read { page: false, title: text_or(name, "Notebook")?, content: format!("{} ({} sections)\n\n{tree}", template(name)?, sections.len()), html: None, breadcrumb: None })
    }

    /// Doc.aspx addresses carry the Graph ids.
    fn by_graph_id(&mut self, parsed: &Parsed, site_ref: &str) -> Res<Option<Read>> {
        let site_id = self.session.graph.site_id(site_ref)?;
        let base = format!("/sites/{site_id}/onenote");
        if let Some(id) = &parsed.graph_page_id {
            let id = encode_uri_component(id);
            let page = self.page(&format!("{base}/pages/{id}/content"), |session| {
                let Some(meta) = caught(session.graph.get(&format!("{base}/pages/{id}?$select=id,title,links")))? else { return Ok("(untitled)".into()) };
                // Reading a title off null would be caught as well.
                let title = text_or(meta.prop("title").ok().flatten(), "")?;
                Ok(if title.is_empty() { "(untitled)".into() } else { title })
            })?;
            return Ok(Some(page));
        }
        let Some(id) = &parsed.graph_section_id else { return Err(Fail::HandBack) };
        let section = self.session.graph.get(&format!("{base}/sections/{id}?$select=displayName"))?;
        let name = text_or(name_of(&section)?.as_ref(), "Section")?;
        self.section(name.clone(), &name, &format!("{base}/sections/{id}/pages?$select=id,title&$top=100")).map(Some)
    }

    /// SharePoint, by the names in the address.
    fn by_name(&mut self, parsed: &Parsed, site_ref: &str, name: &str) -> Res<Option<Read>> {
        let site_id = self.session.graph.site_id(site_ref)?;
        let Some(section) = self.session.sharepoint_section(&site_id, name, parsed.section_guid.as_deref())? else { return Ok(None) };
        let section_id = id_of(&section)?;
        if let Some(title) = truthy(&parsed.page_title) {
            if let Some(page) = self.session.sharepoint_page(&site_id, &section_id, title, parsed.page_guid.as_deref())? {
                let title = text_or(page.name.as_ref(), "")?;
                return self.page(&format!("/sites/{site_id}/onenote/pages/{}/content", page.id), |_| Ok(title)).map(Some);
            }
        }
        // `title: section.displayName`: its length is asked for.
        let Some(Json::Str(name)) = name_of(&section)? else { return Err(Fail::HandBack) };
        self.section(name.clone(), &name, &format!("/sites/{site_id}/onenote/sections/{section_id}/pages?$select=id,title&$top=100")).map(Some)
    }

    /// `listSectionPagesByGuid(guid)`
    fn pages_by_guid(&mut self, guid: &str) -> Res<Vec<Json>> {
        Ok(self.session.list(&format!("/me/onenote/sections/0-{guid}/pages?$select=id,title,links&$top=100"))?.unwrap_or_default())
    }

    fn by_address(&mut self, url: &str) -> Res<Read> {
        let parsed = parse_onenote_url(url)?;
        if let Some(site_ref) = truthy(&parsed.site_ref) {
            if parsed.graph_page_id.is_some() || parsed.graph_section_id.is_some() {
                if let Some(read) = unless_missing(self.by_graph_id(&parsed, site_ref))? {
                    return Ok(read);
                }
            }
            if let Some(name) = truthy(&parsed.section_name) {
                if let Some(read) = unless_missing(self.by_name(&parsed, site_ref, name))? {
                    return Ok(read);
                }
            }
        }
        let guid = truthy(&parsed.section_guid);
        if let (Kind::Page, Some(guid)) = (parsed.kind, guid) {
            let pages = self.pages_by_guid(guid)?;
            let mut chosen = None;
            for page in &pages {
                let address = text_or(web_url_of(page)?.as_ref(), "")?;
                let decoded = jsurl::decode_uri_component(&address).ok_or(HandBack)?;
                if parsed.page_guid.is_some() && last_guid(&decoded) == parsed.page_guid {
                    chosen = Some(page);
                    break;
                }
            }
            if let Some(page) = chosen.or(pages.first()) {
                let title = text_or(page.prop_nullish("title").map_err(|_| HandBack)?, "(untitled)")?;
                return self.page(&format!("/me/onenote/pages/{}/content", id_of(page)?), |_| Ok(title));
            }
        }
        if let (Kind::Page | Kind::Section, Some(guid)) = (parsed.kind, guid) {
            let pages = self.pages_by_guid(guid)?;
            let tree = numbered(&titles(&pages, &["title"])?);
            let name = match caught(self.session.graph.get(&format!("/me/onenote/sections/0-{guid}?$select=displayName")))? {
                Some(section) => text_or(section.prop("displayName").ok().flatten(), "Section")?,
                None => "Section".into(),
            };
            return Ok(Read { page: false, content: format!("{name} ({} pages)\n\n{tree}", pages.len()), title: name, html: None, breadcrumb: None });
        }
        if parsed.kind == Kind::Notebook {
            let read = self.notebook(url);
            if let Some(read) = caught(read)? {
                return Ok(read);
            }
        }
        Err(Fail::Error("Could not parse URL or access content. Supported: page, section, or notebook URLs.".into()))
    }

    fn notebook(&mut self, url: &str) -> Res<Read> {
        let notebook = self.session.get_notebook(url)?;
        let sections = self.session.sections(Some(url))?.ok_or(HandBack)?;
        let tree = numbered(&titles(&sections, &["displayName", "name"])?);
        let name = name_of(&notebook)?;
        Ok(Read { page: false, title: text_or(name.as_ref(), "Notebook")?, content: format!("{} ({} sections)\n\n{tree}", template(name.as_ref())?, sections.len()), html: None, breadcrumb: None })
    }
}

/// The last GUID in a text, small.
fn last_guid(text: &str) -> Option<String> {
    let found = crate::regex::re!(r"[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}", "gi").all(text);
    Some(found.last().map(|m| m.group(0).to_ascii_lowercase()).unwrap_or_default())
}

/// `readOneNoteUrl(url, { downloadAssets })`
pub fn read(url: &str, download: bool, session: &mut Session) -> Res<Read> {
    if render::is_resource(url)? {
        let (title, content) = render::resource(url, session)?;
        return Ok(Read { page: false, title, content, html: None, breadcrumb: None });
    }
    let mut reader = Reader { session, assets: download.then(Assets::default) };
    if is_web_address(url) {
        return reader.by_address(url);
    }
    if !url.contains('/') && looks_like_graph_id(url) {
        if let Some(read) = caught(reader.page(&format!("/me/onenote/pages/{url}/content"), |_| Ok("(untitled)".into())))? {
            return Ok(read);
        }
    }
    reader.by_path(url)
}
