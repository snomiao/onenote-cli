//! Finding a notebook, section or page from what the user typed: a path
//! (`Work/Meetings/Retro`), a Graph ID or a OneNote address (src/graph.ts,
//! `resolveNotebookRef`, `resolveSectionRef`, `resolvePageRef`,
//! `resolveByPath`, `parseOneNoteUrl`), and the lists and items the read-only
//! commands print.
//!
//! The TypeScript works on whatever JSON Graph sends; here every value it
//! reads is checked for the shape it has in Graph's answers (ids and names
//! are strings, lists are arrays), and anything else is `HandBack`, where
//! JavaScript's ways with other types would decide.
//!
//! Path resolution keeps the notebook list in the package directory
//! (`.onenote/notebooks.json`, for a day), as the TypeScript does. The file
//! is written only once the command's outcome is settled (`Session::finish`),
//! so a command handed back leaves nothing behind; the TypeScript then
//! writes it itself.

use std::collections::HashMap;
use std::path::{Path, PathBuf};

use crate::graph::{Done, Fail, Graph, Res};
use crate::json::{self, Json, Object};
use crate::jsurl;
use crate::HandBack;

/// `NOTEBOOK_CACHE_TTL_MS`
const TTL_MS: i64 = 24 * 60 * 60 * 1000;

/// Within this much of the end of the day the notebook list is kept, the
/// JavaScript decides: it reads the clock later.
const TTL_MARGIN_MS: i64 = 60 * 1000;

pub struct Session {
    pub graph: Graph,
    cache_file: PathBuf,
    /// The notebook list to write to `.onenote/notebooks.json`, when the
    /// TypeScript would have written it.
    pending: Option<String>,
    /// The package directory, for what is kept in it.
    pub package_root: PathBuf,
    /// `notebookBaseCache`: where a notebook is now, by its name.
    pub bases: HashMap<String, Option<String>>,
}

/// Where Graph keeps an item: `/me`, or `/sites/<site id>`.
/// With it the name it was found under, `None` for undefined.
pub struct Found {
    pub api_base: String,
    pub id: String,
    pub name: Option<Json>,
}

impl Found {
    /// An id used as it is.
    fn direct(id: &str) -> Found {
        Found { api_base: "/me".into(), id: id.into(), name: None }
    }
}

impl Session {
    /// `patient`: see `Graph`.
    pub fn new(package_root: &Path, patient: bool) -> Result<Session, HandBack> {
        Ok(Session { graph: Graph::new(patient)?, cache_file: package_root.join(".onenote").join("notebooks.json"), pending: None, package_root: package_root.to_path_buf(), bases: HashMap::new() })
    }

    /// Where the package is.
    #[cfg(any(target_os = "linux", target_os = "macos"))]
    pub fn package_root(&self) -> &Path {
        &self.package_root
    }

    /// Writes what the command would have written by now. `HandBack` if it
    /// cannot: the TypeScript would have failed with an error of the file
    /// system, which is left to it.
    pub fn finish(&mut self) -> Result<(), HandBack> {
        if let Some(content) = self.pending.take() {
            let dir = self.cache_file.parent().ok_or(HandBack)?;
            std::fs::create_dir_all(dir).map_err(|_| HandBack)?;
            std::fs::write(&self.cache_file, content).map_err(|_| HandBack)?;
        }
        Ok(())
    }

    /// The command is about to print and to write as it goes: from here on
    /// nothing is handed back, and what goes wrong is an error.
    pub fn begin(&mut self, console: &mut crate::console::Console) -> Result<(), HandBack> {
        if !self.graph.patient() {
            return Err(HandBack);
        }
        self.finish()?;
        crate::js_fallback::commit();
        self.graph.begin();
        console.live();
        Ok(())
    }

    /// A request that changes something (`Graph::change`), after everything
    /// that could still fail: from here on nothing is handed back.
    pub fn change(&mut self, method: &str, path: &str, body: Option<(&str, &str)>) -> Res<Done> {
        self.finish()?;
        self.graph.change(method, path, body)
    }

    /// `(await graphFetch(path)).json().value`, for a list: `None` when
    /// there is none (`?? []`). Anything else than an array there is not
    /// reproduced.
    pub fn list(&mut self, path: &str) -> Res<Option<Vec<Json>>> {
        match self.graph.get(path)? {
            Json::Null => Err(Fail::HandBack),
            Json::Obj(data) => match data.get("value") {
                None | Some(Json::Null) => Ok(None),
                Some(Json::Arr(items)) => Ok(Some(items.clone())),
                Some(_) => Err(Fail::HandBack),
            },
            _ => Ok(None),
        }
    }

    /// `listNotebooks()`: the list, where `.map` and `??` are applied to it.
    pub fn notebooks(&mut self) -> Res<Option<Vec<Json>>> {
        self.list("/me/onenote/notebooks")
    }

    /// `listSections(ref)`
    pub fn sections(&mut self, notebook: Option<&str>) -> Res<Option<Vec<Json>>> {
        let path = match notebook.filter(|r| !r.is_empty()) {
            None => "/me/onenote/sections".to_string(),
            Some(notebook) => {
                let found = self.notebook(notebook)?;
                format!("{}/onenote/notebooks/{}/sections", found.api_base, found.id)
            }
        };
        self.list(&path)
    }

    /// `listSectionGroups(ref)`
    pub fn section_groups(&mut self, notebook: Option<&str>) -> Res<Option<Vec<Json>>> {
        let path = match notebook.filter(|r| !r.is_empty()) {
            None => "/me/onenote/sectionGroups".to_string(),
            Some(notebook) => {
                let found = self.notebook(notebook)?;
                format!("{}/onenote/notebooks/{}/sectionGroups", found.api_base, found.id)
            }
        };
        self.list(&path)
    }

    /// `listPages(ref)`
    pub fn pages(&mut self, section: Option<&str>) -> Res<Option<Vec<Json>>> {
        let path = match section.filter(|r| !r.is_empty()) {
            None => "/me/onenote/pages".to_string(),
            Some(section) => {
                let found = self.section(section)?;
                format!("{}/onenote/sections/{}/pages", found.api_base, found.id)
            }
        };
        self.list(&path)
    }

    /// `getNotebook(ref)`
    pub fn get_notebook(&mut self, notebook: &str) -> Res<Json> {
        let found = self.notebook(notebook)?;
        self.graph.get(&format!("{}/onenote/notebooks/{}", found.api_base, found.id))
    }

    /// `getSection(ref)`
    pub fn get_section(&mut self, section: &str) -> Res<Json> {
        let found = self.section(section)?;
        self.graph.get(&format!("{}/onenote/sections/{}", found.api_base, found.id))
    }

    /// `getPage(ref)`
    pub fn get_page(&mut self, page: &str) -> Res<Json> {
        let found = self.page(page)?;
        self.graph.get(&format!("{}/onenote/pages/{}", found.api_base, found.id))
    }

    /// `resolveNotebookRef(ref)`
    pub fn notebook(&mut self, reference: &str) -> Res<Found> {
        if !is_web_address(reference) {
            if looks_like_notebook_id(reference) {
                return Ok(Found::direct(reference));
            }
            let path = self.by_path(reference)?;
            return match path.notebook_id.filter(|id| !id.is_empty()) {
                Some(id) => Ok(Found { api_base: path.api_base, id, name: path.notebook_name }),
                None => Err(Fail::Error(format!("Path '{reference}' does not resolve to a notebook."))),
            };
        }
        let parsed = parse_onenote_url(reference)?;
        if let Some(id) = parsed.notebook_id.filter(|id| !id.is_empty()) {
            return Ok(Found { api_base: "/me".into(), id, name: parsed.notebook_name.map(Json::Str) });
        }
        let (Some(site_ref), Some(name)) = (truthy(&parsed.site_ref), truthy(&parsed.notebook_name)) else {
            return Err(Fail::Error("URL does not point to a notebook with a resolvable name.".into()));
        };
        let site_id = self.graph.site_id(site_ref)?;
        match self.sharepoint_notebook(&site_id, name)? {
            Some(found) => Ok(found),
            None => Err(Fail::Error(format!("Notebook '{name}' not found."))),
        }
    }

    /// `resolveSharePointNotebook(siteId, name)`
    pub fn sharepoint_notebook(&mut self, site_id: &str, name: &str) -> Res<Option<Found>> {
        let path = format!("/sites/{site_id}/onenote/notebooks?$filter=displayName eq '{}'&$select=id,displayName&$top=50", odata_escape(name));
        let items = self.list(&path)?.unwrap_or_default();
        match &items[..] {
            [] => Ok(None),
            [notebook] => Ok(Some(Found {
                api_base: format!("/sites/{site_id}"),
                id: id_of(notebook)?,
                name: Some(notebook.prop_nullish("displayName").map_err(|_| HandBack)?.cloned().unwrap_or_else(|| json::string(name))),
            })),
            _ => {
                let mut lines = Vec::new();
                for notebook in &items {
                    lines.push(format!("  - {}", template(notebook.prop("id").map_err(|_| HandBack)?)?));
                }
                Err(Fail::Error(format!(
                    "Multiple notebooks named '{name}' in site ({} matches). Please rename for uniqueness or pass a Graph ID.\nCandidates:\n{}",
                    items.len(),
                    lines.join("\n")
                )))
            }
        }
    }

    /// `resolveSectionRef(ref)`
    pub fn section(&mut self, reference: &str) -> Res<Found> {
        if !is_web_address(reference) {
            if reference.contains('/') || !looks_like_graph_id(reference) {
                let path = self.by_path(reference)?;
                return match path.section_id.filter(|id| !id.is_empty()) {
                    Some(id) => Ok(Found { api_base: path.api_base, id, name: path.section_name }),
                    None => Err(Fail::Error(format!("Path '{reference}' does not resolve to a section (need notebook/section)."))),
                };
            }
            return Ok(Found::direct(reference));
        }
        let parsed = parse_onenote_url(reference)?;
        if let Some(site_ref) = truthy(&parsed.site_ref) {
            let site_id = self.graph.site_id(site_ref)?;
            // `parsed.sectionName ?? parsed.fileName`, used if not empty.
            let name = parsed.section_name.as_ref().or(parsed.file_name.as_ref()).filter(|name| !name.is_empty());
            if let Some(name) = name {
                if let Some(section) = self.sharepoint_section(&site_id, name, parsed.section_guid.as_deref())? {
                    return Ok(Found { api_base: format!("/sites/{site_id}"), id: id_of(&section)?, name: name_of(&section)? });
                }
            }
        }
        if let Some(guid) = truthy(&parsed.section_guid) {
            let name = parsed.section_name.clone().or(parsed.file_name.clone()).map(Json::Str);
            return Ok(Found { api_base: "/me".into(), id: format!("0-{guid}"), name });
        }
        Err(Fail::Error("URL does not point to a specific section.".into()))
    }

    /// `resolvePageRef(ref)`
    pub fn page(&mut self, reference: &str) -> Res<Found> {
        if !is_web_address(reference) {
            if reference.contains('/') || !looks_like_graph_id(reference) {
                let path = self.by_path(reference)?;
                return match path.page_id.filter(|id| !id.is_empty()) {
                    Some(id) => Ok(Found { api_base: path.api_base, id, name: path.page_title }),
                    None => Err(Fail::Error(format!("Path '{reference}' does not resolve to a page (need notebook/section/page)."))),
                };
            }
            return Ok(Found::direct(reference));
        }
        let parsed = parse_onenote_url(reference)?;
        let (Some(site_ref), Some(section_name), Some(title)) = (truthy(&parsed.site_ref), truthy(&parsed.section_name), truthy(&parsed.page_title)) else {
            return Err(Fail::Error("URL does not point to a specific page (need both section and page in wd=target).".into()));
        };
        let site_id = self.graph.site_id(site_ref)?;
        let Some(section) = self.sharepoint_section(&site_id, section_name, parsed.section_guid.as_deref())? else {
            return Err(Fail::Error(format!("Section '{section_name}' not found.")));
        };
        match self.sharepoint_page(&site_id, &id_of(&section)?, title, parsed.page_guid.as_deref())? {
            Some(found) => Ok(found),
            None => {
                let label = template(section.prop("displayName").map_err(|_| HandBack)?)?;
                Err(Fail::Error(format!("Page '{title}' not found in section '{label}'.")))
            }
        }
    }

    /// `resolveSharePointPage(siteId, sectionId, title, guid)`
    pub fn sharepoint_page(&mut self, site_id: &str, section_id: &str, title: &str, guid: Option<&str>) -> Res<Option<Found>> {
        let path = format!("/sites/{site_id}/onenote/sections/{section_id}/pages?$filter=title eq '{}'&$select=id,title,links&$top=50", odata_escape(title));
        let items = self.list(&path)?.unwrap_or_default();
        let mut page = match items.first() {
            None => return Ok(None),
            Some(first) => first,
        };
        if let Some(guid) = guid.filter(|guid| items.len() > 1 && !guid.is_empty()) {
            for item in &items {
                if client_url_names(item, "page-id", guid)? {
                    page = item;
                    break;
                }
            }
        }
        // mapOne reads these, and throws for a page that is null.
        if matches!(page, Json::Null) {
            return Err(Fail::HandBack);
        }
        Ok(Some(Found {
            api_base: format!("/sites/{site_id}"),
            id: id_of(page)?,
            name: Some(page.prop_nullish("title").map_err(|_| HandBack)?.cloned().unwrap_or_else(|| json::string("(untitled)"))),
        }))
    }

    /// `resolveSharePointSection(siteId, name, guid)`
    pub fn sharepoint_section(&mut self, site_id: &str, name: &str, guid: Option<&str>) -> Res<Option<Json>> {
        let path = format!("/sites/{site_id}/onenote/sections?$filter=displayName eq '{}'&$select=id,displayName,links&$top=50", odata_escape(name));
        let items = self.list(&path)?.unwrap_or_default();
        if items.is_empty() {
            return Ok(None);
        }
        let guid = guid.filter(|guid| !guid.is_empty());
        let Some(guid) = guid.filter(|_| items.len() > 1) else { return Ok(Some(items[0].clone())) };
        for section in &items {
            if client_url_names(section, "section-id", guid)? {
                return Ok(Some(section.clone()));
            }
        }
        Ok(Some(items[0].clone()))
    }

    /// `getCachedNotebooks(force)`: the notebook list, from the file when it
    /// is less than a day old.
    pub fn cached_notebooks(&mut self, force: bool) -> Res<Vec<Json>> {
        if !force {
            if let Some(notebooks) = self.read_cache()? {
                return Ok(notebooks);
            }
        }
        // `fresh.map(...)`: a list there must be.
        let fresh = self.notebooks()?.ok_or(HandBack)?;
        let mut slim = Vec::new();
        for notebook in &fresh {
            if matches!(notebook, Json::Null) {
                return Err(Fail::HandBack);
            }
            let get = |key: &str| notebook.prop(key).ok().flatten().cloned();
            let links = notebook.prop("links").ok().flatten();
            let href = |which: &str| -> Option<Json> { links.and_then(|links| links.prop_nullish(which).ok().flatten()).and_then(|link| link.prop("href").ok().flatten()).cloned() };
            // `web ?? client`: the client address when the web one is
            // missing or null.
            let web_url = match href("oneNoteWebUrl") {
                Some(Json::Null) | None => href("oneNoteClientUrl"),
                some => some,
            };
            let mut entry = Object::new();
            for (key, value) in [("id", get("id")), ("displayName", get("displayName")), ("webUrl", web_url), ("lastModifiedDateTime", get("lastModifiedDateTime"))] {
                if let Some(value) = value {
                    entry.set(key, value);
                }
            }
            slim.push(Json::Obj(entry));
        }
        let mut file = Object::new();
        file.set("cachedAt", Json::Str(iso_now()?));
        file.set("notebooks", Json::Arr(slim.clone()));
        self.pending = Some(Json::Obj(file).pretty());
        Ok(slim)
    }

    /// `loadNotebookCache()`: `None` where it gives null.
    fn read_cache(&self) -> Res<Option<Vec<Json>>> {
        if let Some(pending) = &self.pending {
            // Written earlier in this command.
            let Ok(Json::Obj(file)) = json::parse(pending) else { return Err(Fail::HandBack) };
            return match file.get("notebooks") {
                Some(Json::Arr(notebooks)) => Ok(Some(notebooks.clone())),
                _ => Err(Fail::HandBack),
            };
        }
        let bytes = match std::fs::read(&self.cache_file) {
            Ok(bytes) => bytes,
            Err(err) if err.kind() == std::io::ErrorKind::NotFound => return Ok(None),
            Err(_) => return Err(Fail::HandBack),
        };
        let text = String::from_utf8(bytes).map_err(|_| HandBack)?;
        if text.starts_with('\u{feff}') {
            return Err(Fail::HandBack);
        }
        let parsed = match json::parse(&text) {
            Ok(parsed) => parsed,
            Err(json::ParseError::Syntax) => return Ok(None),
            Err(json::ParseError::Unsupported) => return Err(Fail::HandBack),
        };
        let Json::Obj(file) = parsed else {
            // null, and anything that is not an object, or an array (which
            // has no cachedAt): no list.
            return Ok(None);
        };
        let cached_at = match file.get("cachedAt") {
            Some(Json::Str(at)) => parse_iso(at).ok_or(HandBack)?,
            _ => return Ok(None),
        };
        let age = now_ms()? - cached_at;
        if (age - TTL_MS).abs() <= TTL_MARGIN_MS {
            return Err(Fail::HandBack);
        }
        if age > TTL_MS {
            return Ok(None);
        }
        match file.get("notebooks") {
            Some(Json::Arr(notebooks)) => Ok(Some(notebooks.clone())),
            _ => Ok(None),
        }
    }

    /// `resolveByPath(path)`
    pub fn by_path(&mut self, path: &str) -> Res<ByPath> {
        let segments: Vec<&str> = path.split('/').filter(|s| !s.is_empty()).collect();
        if segments.is_empty() {
            return Err(Fail::Error("Empty path.".into()));
        }
        if segments.len() > 3 {
            return Err(Fail::Error(format!("Path too deep (max 3 segments): {path}")));
        }
        let notebook_name = segments[0];
        let named = |notebooks: Vec<Json>| -> Res<Vec<Json>> {
            let mut out = Vec::new();
            for notebook in notebooks {
                if matches!(notebook, Json::Null) {
                    return Err(Fail::HandBack);
                }
                if notebook.prop("displayName").ok().flatten() == Some(&Json::Str(notebook_name.to_string())) {
                    out.push(notebook);
                }
            }
            Ok(out)
        };
        let mut notebooks = named(self.cached_notebooks(false)?)?;
        if notebooks.is_empty() {
            notebooks = named(self.cached_notebooks(true)?)?;
            if notebooks.is_empty() {
                return Err(Fail::Error(format!("Notebook '{notebook_name}' not found. Run 'onenote notebooks list' to see available names.")));
            }
        }
        if notebooks.len() > 1 {
            let mut lines = Vec::new();
            for notebook in &notebooks {
                let id = template(notebook.prop("id").map_err(|_| HandBack)?)?;
                // The cached `webUrl`, as `links.oneNoteWebUrl.href`.
                let url = shown_url(notebook.prop("webUrl").map_err(|_| HandBack)?)?;
                lines.push(format!("  - {id}{url} [{notebook_name}]"));
            }
            return Err(Fail::Error(format!(
                "Multiple notebooks named '{notebook_name}' ({} matches). Please rename for uniqueness or use URL/ID.\nCandidates:\n{}",
                notebooks.len(),
                lines.join("\n")
            )));
        }
        let notebook = &notebooks[0];
        let found = match notebook.prop("webUrl").map_err(|_| HandBack)? {
            Some(Json::Str(url)) if !url.is_empty() => {
                // Another path or an ID there would lead elsewhere again.
                if !is_web_address(url) {
                    return Err(Fail::HandBack);
                }
                self.notebook(url)?
            }
            Some(url) if url.truthy() => return Err(Fail::HandBack),
            _ => Found { api_base: "/me".into(), id: id_of(notebook)?, name: Some(json::string(notebook_name)) },
        };
        let mut out = ByPath {
            api_base: found.api_base.clone(),
            notebook_id: Some(found.id.clone()),
            notebook_name: found.name.clone(),
            section_id: None,
            section_name: None,
            page_id: None,
            page_title: None,
        };
        if segments.len() == 1 {
            return Ok(out);
        }

        // The section, among the notebook's.
        let section_name = segments[1];
        let path = format!(
            "{}/onenote/sections?$filter=displayName eq '{}'&$expand=parentNotebook($select=id)&$select=id,displayName,links&$top=50",
            found.api_base,
            odata_escape(section_name)
        );
        let sections = match self.list(&path) {
            // A 404 sends the TypeScript to the files of `onenote sync`.
            Err(Fail::Status { status: 404, .. }) => return Err(Fail::HandBack),
            other => other?.unwrap_or_default(),
        };
        let mut candidates = Vec::new();
        for section in sections {
            if matches!(section, Json::Null) {
                return Err(Fail::HandBack);
            }
            // `!s.parentNotebook?.id || s.parentNotebook.id === notebookId`
            let parent = section.prop("parentNotebook").map_err(|_| HandBack)?;
            let parent_id = match parent {
                None | Some(Json::Null) => None,
                Some(parent) => parent.prop("id").map_err(|_| HandBack)?,
            };
            let keep = match parent_id {
                None => true,
                Some(id) if !id.truthy() => true,
                Some(Json::Str(id)) => *id == found.id,
                Some(_) => false,
            };
            if keep {
                candidates.push(section);
            }
        }
        let section = unique(candidates, "section", section_name, Some(notebook_name))?;
        let section_id = id_of(&section)?;
        out.section_id = Some(section_id.clone());
        out.section_name = name_of(&section)?;
        if segments.len() == 2 {
            return Ok(out);
        }

        // The page, in that section.
        let title = segments[2];
        let path = format!("{}/onenote/sections/{section_id}/pages?$filter=title eq '{}'&$select=id,title,links&$top=50", found.api_base, odata_escape(title));
        let pages = match self.list(&path) {
            Err(Fail::Status { status: 404, .. }) => return Err(Fail::HandBack),
            other => other?.unwrap_or_default(),
        };
        let page = unique(pages, "page", title, Some(&format!("{notebook_name}/{section_name}")))?;
        out.page_id = Some(id_of(&page)?);
        out.page_title = page.prop("title").map_err(|_| HandBack)?.cloned();
        Ok(out)
    }
}

/// What a path led to; the names are `None` for undefined.
pub struct ByPath {
    pub api_base: String,
    pub notebook_id: Option<String>,
    pub notebook_name: Option<Json>,
    pub section_id: Option<String>,
    pub section_name: Option<Json>,
    pub page_id: Option<String>,
    pub page_title: Option<Json>,
}

/// `uniqueOrThrow(items, kind, name, parent)`
fn unique(items: Vec<Json>, kind: &str, name: &str, parent: Option<&str>) -> Res<Json> {
    let context = parent.map(|parent| format!(" in '{parent}'")).unwrap_or_default();
    match items.len() {
        0 => Err(Fail::Error(format!("{kind} '{name}'{context} not found."))),
        1 => Ok(items.into_iter().next().expect("one")),
        count => {
            let mut lines = Vec::new();
            for item in &items {
                let id = template(item.prop("id").map_err(|_| HandBack)?)?;
                let label = match (item.prop_nullish("displayName").map_err(|_| HandBack)?, item.prop_nullish("title").map_err(|_| HandBack)?) {
                    (Some(label), _) | (None, Some(label)) => template(Some(label))?,
                    (None, None) => "(untitled)".to_string(),
                };
                lines.push(format!("  - {id}{} [{label}]", shown_url(link_of(item)?)?));
            }
            Err(Fail::Error(format!("Multiple {kind}s named '{name}'{context} ({count} matches). Please rename for uniqueness or use URL/ID.\nCandidates:\n{}", lines.join("\n"))))
        }
    }
}

/// `i.links?.oneNoteWebUrl?.href ?? i.links?.oneNoteClientUrl?.href`
fn link_of(item: &Json) -> Result<Option<&Json>, HandBack> {
    let links = item.prop("links").map_err(|_| HandBack)?;
    for which in ["oneNoteWebUrl", "oneNoteClientUrl"] {
        let link = match links {
            None | Some(Json::Null) => None,
            Some(links) => links.prop(which).map_err(|_| HandBack)?,
        };
        let href = match link {
            None | Some(Json::Null) => None,
            Some(link) => link.prop("href").map_err(|_| HandBack)?,
        };
        match href {
            None | Some(Json::Null) => continue,
            Some(href) => return Ok(Some(href)),
        }
    }
    Ok(None)
}

/// `${url ? ` ${url}` : ""}` for an address that may be missing (`?? ""`).
fn shown_url(url: Option<&Json>) -> Result<String, HandBack> {
    match url {
        None | Some(Json::Null) => Ok(String::new()),
        Some(url) if !url.truthy() => Ok(String::new()),
        Some(url) => Ok(format!(" {}", template(Some(url))?)),
    }
}

/// Whether `decodeURIComponent(links.oneNoteClientUrl.href)` names `guid`
/// after `<key>=` (extractSectionIdFromClientUrl, extractPageIdFromClientUrl).
fn client_url_names(item: &Json, key: &str, guid: &str) -> Result<bool, HandBack> {
    if matches!(item, Json::Null) {
        return Err(HandBack);
    }
    let links = item.prop("links").map_err(|_| HandBack)?;
    let link = match links {
        None | Some(Json::Null) => None,
        Some(links) => links.prop("oneNoteClientUrl").map_err(|_| HandBack)?,
    };
    let href = match link {
        None | Some(Json::Null) => None,
        Some(link) => link.prop("href").map_err(|_| HandBack)?,
    };
    let href = match href {
        None => return Ok(false),
        Some(href) if !href.truthy() => return Ok(false),
        Some(Json::Str(href)) => href,
        Some(_) => return Err(HandBack),
    };
    // A decoding error is thrown, and not caught.
    let decoded = jsurl::decode_uri_component(href).ok_or(HandBack)?;
    let chars: Vec<char> = decoded.chars().collect();
    let found = scan::find(&chars, &format!("{key}="), 0, |at| {
        let run = scan::run(&chars, at, |c| c.is_ascii_hexdigit() || c == '-');
        (run > 0).then(|| chars[at..at + run].iter().collect::<String>())
    });
    Ok(found.unwrap_or_default().to_ascii_lowercase() == guid)
}

/// `item.displayName`
pub fn name_of(item: &Json) -> Result<Option<Json>, HandBack> {
    Ok(item.prop("displayName").map_err(|_| HandBack)?.cloned())
}

/// `item.links?.oneNoteWebUrl?.href`, where null and undefined are both `None`.
pub fn web_url_of(item: &Json) -> Result<Option<Json>, HandBack> {
    let mut at = item;
    for key in ["links", "oneNoteWebUrl", "href"] {
        match at.prop_nullish(key).map_err(|_| HandBack)? {
            Some(value) => at = value,
            None => return Ok(None),
        }
    }
    Ok(Some(at.clone()))
}

/// An id, put into a path with a template literal.
pub fn id_of(item: &Json) -> Result<String, HandBack> {
    match item.prop("id").map_err(|_| HandBack)? {
        Some(Json::Str(id)) => Ok(id.clone()),
        _ => Err(HandBack),
    }
}

/// What a template literal makes of a value (`undefined` for a missing one).
pub fn template(value: Option<&Json>) -> Result<String, HandBack> {
    match value {
        None => Ok("undefined".into()),
        Some(value) => value.to_js_string().ok_or(HandBack),
    }
}

pub fn truthy(value: &Option<String>) -> Option<&str> {
    value.as_deref().filter(|value| !value.is_empty())
}

/// `/^https?:\/\//i.test(text)`
pub fn is_web_address(text: &str) -> bool {
    let starts = |prefix: &str| text.get(..prefix.len()).is_some_and(|start| start.eq_ignore_ascii_case(prefix));
    starts("http://") || starts("https://")
}

/// `/^[0-9]-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i`
fn looks_like_notebook_id(text: &str) -> bool {
    let bytes = text.as_bytes();
    bytes.len() == 38 && bytes[0].is_ascii_digit() && bytes[1] == b'-' && is_guid(&text[2..])
}

/// `/^[0-9]-[0-9a-f-]{10,}(?:![0-9]-[0-9a-f-]{10,})?$/i`
pub fn looks_like_graph_id(text: &str) -> bool {
    let part = |part: &str| {
        let bytes = part.as_bytes();
        bytes.len() >= 12 && bytes[0].is_ascii_digit() && bytes[1] == b'-' && bytes[2..].iter().all(|b| b.is_ascii_hexdigit() || *b == b'-')
    };
    match text.split_once('!') {
        None => part(text),
        Some((first, second)) => part(first) && part(second),
    }
}

/// 8-4-4-4-12 hexadecimal digits.
fn is_guid(text: &str) -> bool {
    let bytes = text.as_bytes();
    bytes.len() == 36 && bytes.iter().enumerate().all(|(i, b)| if matches!(i, 8 | 13 | 18 | 23) { *b == b'-' } else { b.is_ascii_hexdigit() })
}

/// `odataEscape`
fn odata_escape(text: &str) -> String {
    text.replace('\'', "''")
}

/// `normalizeRef` in src/index.ts: one quote off the front and one off the
/// end.
pub fn normalize_ref(text: &str) -> &str {
    let quote = |c: char| c == '"' || c == '\'';
    let text = text.strip_prefix(quote).unwrap_or(text);
    text.strip_suffix(quote).unwrap_or(text)
}

// ── OneNote addresses ────────────────────────────────────────────────────────

/// What `parseOneNoteUrl` finds in an address (the fields the resolvers read).
#[derive(Debug, Default, PartialEq)]
pub struct Parsed {
    pub kind: Kind,
    pub section_guid: Option<String>,
    pub page_guid: Option<String>,
    pub notebook_id: Option<String>,
    pub file_name: Option<String>,
    pub site_ref: Option<String>,
    pub notebook_name: Option<String>,
    pub section_name: Option<String>,
    pub page_title: Option<String>,
    /// The Graph ids in Doc.aspx's `wdsectionfileid` and `wdpartid`.
    pub graph_section_id: Option<String>,
    pub graph_page_id: Option<String>,
}

/// `type`
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub enum Kind {
    Page,
    Section,
    Notebook,
    #[default]
    Unknown,
}

/// Regular-expression searches of parseOneNoteUrl, written out. Each works on
/// characters; the patterns' classes are all ASCII, so this finds what the
/// JavaScript finds in UTF-16.
pub mod scan {
    /// The first place at or after `from` where `literal` stands (ASCII, any
    /// case) and `then` accepts what follows it.
    pub fn find<T>(chars: &[char], literal: &str, from: usize, mut then: impl FnMut(usize) -> Option<T>) -> Option<T> {
        let literal: Vec<char> = literal.chars().collect();
        let mut at = from;
        while at + literal.len() <= chars.len() {
            if chars[at..at + literal.len()].iter().zip(&literal).all(|(a, b)| a.eq_ignore_ascii_case(b)) {
                if let Some(found) = then(at + literal.len()) {
                    return Some(found);
                }
            }
            at += 1;
        }
        None
    }

    /// How many characters from `at` on `class` takes.
    pub fn run(chars: &[char], at: usize, class: impl Fn(char) -> bool) -> usize {
        chars[at.min(chars.len())..].iter().take_while(|c| class(**c)).count()
    }

    /// Whether 8-4-4-4-12 hexadecimal digits stand at `at`.
    pub fn guid(chars: &[char], at: usize) -> bool {
        at + 36 <= chars.len() && chars[at..at + 36].iter().enumerate().all(|(i, c)| if matches!(i, 8 | 13 | 18 | 23) { *c == '-' } else { c.is_ascii_hexdigit() })
    }

    pub fn text(chars: &[char], from: usize, to: usize) -> String {
        chars[from..to].iter().collect()
    }

    /// What `.` does not match.
    pub fn line_end(c: char) -> bool {
        matches!(c, '\n' | '\r' | '\u{2028}' | '\u{2029}')
    }

    /// `(?:[^<stop>\\]|\\.)*` from `at`: where it ends.
    pub fn escaped_run(chars: &[char], mut at: usize, stop: char) -> usize {
        while at < chars.len() {
            match chars[at] {
                c if c == stop => break,
                '\\' => {
                    if chars.get(at + 1).is_some_and(|c| !line_end(*c)) {
                        at += 2;
                    } else {
                        break;
                    }
                }
                _ => at += 1,
            }
        }
        at
    }
}

/// `s.replace(/\\(.)/g, "$1")`
fn unescape_name(text: &str) -> String {
    let chars: Vec<char> = text.chars().collect();
    let mut out = String::new();
    let mut at = 0;
    while at < chars.len() {
        if chars[at] == '\\' && chars.get(at + 1).is_some_and(|c| !scan::line_end(*c)) {
            out.push(chars[at + 1]);
            at += 2;
        } else {
            out.push(chars[at]);
            at += 1;
        }
    }
    out
}

/// `.replace(/\.one$/i, "")`
fn strip_one(text: &str) -> String {
    match text.len().checked_sub(4).and_then(|at| text.get(at..)) {
        Some(end) if end.eq_ignore_ascii_case(".one") => text[..text.len() - 4].to_string(),
        _ => text.to_string(),
    }
}

fn ends_with_ci(text: &str, end: &str) -> bool {
    text.len() >= end.len() && text.get(text.len() - end.len()..).is_some_and(|tail| tail.eq_ignore_ascii_case(end))
}

/// `parseOneNoteUrl(url)`. `HandBack` where it throws (a percent sign that
/// does not start an escape) or where the address is one jsurl.rs does not
/// read.
pub fn parse_onenote_url(url: &str) -> Result<Parsed, HandBack> {
    let decoded = jsurl::decode_uri_component(url).ok_or(HandBack)?;
    let chars: Vec<char> = decoded.chars().collect();
    let mut out = Parsed::default();

    // /sourcedoc=\{?([0-9a-f-]+)\}?/i
    let hex_or_dash = |c: char| c.is_ascii_hexdigit() || c == '-';
    out.section_guid = scan::find(&chars, "sourcedoc=", 0, |at| {
        let at = if chars.get(at) == Some(&'{') && scan::run(&chars, at + 1, hex_or_dash) > 0 { at + 1 } else { at };
        let run = scan::run(&chars, at, hex_or_dash);
        (run > 0).then(|| scan::text(&chars, at, at + run).to_ascii_lowercase())
    });

    // The SharePoint site, and the last segment of the path.
    match jsurl::parse_page_address(url) {
        jsurl::Parsed::Url(address) => {
            if ends_with_ci(&address.host, "sharepoint.com") {
                // A decoding error here is caught: nothing from the path.
                if let Some(path) = jsurl::decode_uri_component(&address.path) {
                    let p: Vec<char> = path.chars().collect();
                    let not_slash = |c: char| c != '/';
                    let personal = scan::find(&p, "/personal/", 0, |at| {
                        let run = scan::run(&p, at, not_slash);
                        (run > 0).then(|| scan::text(&p, at - 9, at + run))
                    });
                    // /\/(sites|teams)\/([^/]+)/i
                    let site = (0..p.len()).find_map(|at| {
                        ["/sites/", "/teams/"].iter().find_map(|word| {
                            let end = at + word.len();
                            let here = end <= p.len() && scan::text(&p, at, end).eq_ignore_ascii_case(word);
                            let run = if here { scan::run(&p, end, not_slash) } else { 0 };
                            (run > 0).then(|| (scan::text(&p, at + 1, end - 1), scan::text(&p, end, end + run)))
                        })
                    });
                    if let Some(personal) = personal {
                        out.site_ref = Some(format!("{}:/{personal}:", address.host));
                    } else if let Some((kind, name)) = site {
                        out.site_ref = Some(format!("{}:/{kind}/{name}:", address.host));
                    }
                    if let Some(last) = path.split('/').rfind(|s| !s.is_empty()) {
                        if !ends_with_ci(last, ".aspx") {
                            if ends_with_ci(last, ".one") {
                                out.file_name = Some(strip_one(last));
                            } else {
                                out.notebook_name = Some(last.to_string());
                            }
                        }
                    }
                }
            }
        }
        // `new URL` throws, and that is caught.
        jsurl::Parsed::Invalid => {}
        jsurl::Parsed::Unsure => return Err(HandBack),
    }

    // /[?&]file=([^&]+)/i, decoded once more (not caught).
    let file = (0..chars.len()).find_map(|at| {
        if !matches!(chars[at], '?' | '&') {
            return None;
        }
        let end = at + 1 + 5;
        if end > chars.len() || !scan::text(&chars, at + 1, end).eq_ignore_ascii_case("file=") {
            return None;
        }
        let run = scan::run(&chars, end, |c| c != '&');
        (run > 0).then(|| scan::text(&chars, end, end + run))
    });
    if let Some(file) = file {
        out.file_name = Some(strip_one(&jsurl::decode_uri_component(&file).ok_or(HandBack)?));
    }

    // wd=target(...) with `\)` escapes.
    let target = scan::find(&chars, "wd=target(", 0, |at| {
        let end = scan::escaped_run(&chars, at, ')');
        (chars.get(end) == Some(&')')).then(|| scan::text(&chars, at, end))
    });
    if let Some(target) = target {
        let t: Vec<char> = target.chars().collect();
        // /((?:[^|\\]|\\.)+)\|(guid)/gi, every match.
        let pair_at = |from: usize| {
            (from..t.len()).find_map(|start| {
                let end = scan::escaped_run(&t, start, '|');
                (end > start && t.get(end) == Some(&'|') && scan::guid(&t, end + 1)).then_some((start, end))
            })
        };
        let mut pairs = Vec::new();
        let mut from = 0;
        while let Some((start, end)) = pair_at(from) {
            pairs.push((scan::text(&t, start, end), scan::text(&t, end + 1, end + 37).to_ascii_lowercase()));
            from = end + 37;
        }
        if let Some((name, guid)) = pairs.first() {
            out.section_name = Some(strip_one(&unescape_name(name)));
            out.section_guid = Some(guid.clone());
        }
        if let Some((name, guid)) = pairs.get(1) {
            out.page_title = Some(unescape_name(name.strip_prefix('/').unwrap_or(name)));
            out.page_guid = Some(guid.clone());
        } else if pairs.is_empty() {
            let segments: Vec<String> = target.split('/').map(unescape_name).filter(|s| !s.is_empty()).collect();
            if let Some(index) = segments.iter().position(|s| ends_with_ci(s, ".one")) {
                if truthy(&out.section_name).is_none() {
                    out.section_name = Some(strip_one(&segments[index]));
                }
                if let Some(next) = segments.get(index + 1) {
                    if truthy(&out.page_title).is_none() {
                        out.page_title = Some(next.clone());
                    }
                }
            }
        }
    }

    // /wdsectionfileid=\{?(guid)\}?/i and /wdpartid=\{?(guid)\}?\{(\d+)\}/i
    let guid_at = |at: usize| {
        let at = if chars.get(at) == Some(&'{') { at + 1 } else { at };
        scan::guid(&chars, at).then(|| (scan::text(&chars, at, at + 36).to_ascii_lowercase(), at + 36))
    };
    if let Some((file, _)) = scan::find(&chars, "wdsectionfileid=", 0, guid_at) {
        out.graph_section_id = Some(format!("1-{file}"));
        let part = scan::find(&chars, "wdpartid=", 0, |at| {
            let (guid, end) = guid_at(at)?;
            let end = if chars.get(end) == Some(&'}') { end + 1 } else { end };
            let digits = scan::run(&chars, end + 1, |c| c.is_ascii_digit());
            (chars.get(end) == Some(&'{') && digits > 0 && chars.get(end + 1 + digits) == Some(&'}')).then(|| (guid, scan::text(&chars, end + 1, end + 1 + digits)))
        });
        out.graph_page_id = part.map(|(guid, revision)| format!("1-{}!{revision}-{file}", guid.replace('-', "")));
    }

    if truthy(&out.section_name).is_none() && truthy(&out.file_name).is_some() && truthy(&out.section_guid).is_some() {
        out.section_name = out.file_name.clone();
    }

    // /notebooks\/(1-[0-9a-f-]+)/i
    out.notebook_id = scan::find(&chars, "notebooks/1-", 0, |at| {
        let run = scan::run(&chars, at, hex_or_dash);
        (run > 0).then(|| format!("{}{}", scan::text(&chars, at - 2, at), scan::text(&chars, at, at + run)))
    });
    out.kind = if out.graph_page_id.is_some() || (out.page_guid.is_some() && truthy(&out.section_guid).is_some()) {
        Kind::Page
    } else if truthy(&out.section_guid).is_some() || out.graph_section_id.is_some() {
        Kind::Section
    } else if out.notebook_id.is_some() || truthy(&out.notebook_name).is_some() {
        Kind::Notebook
    } else {
        Kind::Unknown
    };
    Ok(out)
}

// ── time ─────────────────────────────────────────────────────────────────────

fn now_ms() -> Result<i64, HandBack> {
    let since = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map_err(|_| HandBack)?;
    i64::try_from(since.as_millis()).map_err(|_| HandBack)
}

/// Days since 1970-01-01 of a date of the proleptic Gregorian calendar.
fn days_from_civil(year: i64, month: i64, day: i64) -> i64 {
    let y = if month <= 2 { year - 1 } else { year };
    let era = y.div_euclid(400);
    let yoe = y - era * 400;
    let mp = (month + 9) % 12;
    let doy = (153 * mp + 2) / 5 + day - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146097 + doe - 719468
}

fn civil_from_days(days: i64) -> (i64, i64, i64) {
    let z = days + 719468;
    let era = z.div_euclid(146097);
    let doe = z - era * 146097;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let day = doy - (153 * mp + 2) / 5 + 1;
    let month = if mp < 10 { mp + 3 } else { mp - 9 };
    (yoe + era * 400 + i64::from(month <= 2), month, day)
}

/// `new Date().toISOString()`
fn iso_now() -> Result<String, HandBack> {
    Ok(iso(now_ms()?))
}

fn iso(ms: i64) -> String {
    let (days, rest) = (ms.div_euclid(86_400_000), ms.rem_euclid(86_400_000));
    let (year, month, day) = civil_from_days(days);
    format!("{year:04}-{month:02}-{day:02}T{:02}:{:02}:{:02}.{:03}Z", rest / 3_600_000, rest / 60_000 % 60, rest / 1000 % 60, rest % 1000)
}

/// `Date.parse(text)` for the one form `toISOString()` writes (years 1000 to
/// 9999); `None` for any other text, which the JavaScript reads its own way.
fn parse_iso(text: &str) -> Option<i64> {
    let b = text.as_bytes();
    if b.len() != 24 || b[4] != b'-' || b[7] != b'-' || b[10] != b'T' || b[13] != b':' || b[16] != b':' || b[19] != b'.' || b[23] != b'Z' {
        return None;
    }
    let number = |from: usize, to: usize| -> Option<i64> { text.get(from..to).filter(|s| s.bytes().all(|b| b.is_ascii_digit())).and_then(|s| s.parse().ok()) };
    let (year, month, day) = (number(0, 4)?, number(5, 7)?, number(8, 10)?);
    let (hour, minute, second, milli) = (number(11, 13)?, number(14, 16)?, number(17, 19)?, number(20, 23)?);
    let leap = (year % 4 == 0 && year % 100 != 0) || year % 400 == 0;
    let days_in_month = [31, if leap { 29 } else { 28 }, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    if year < 1000 || !(1..=12).contains(&month) || day < 1 || day > days_in_month[month as usize - 1] || hour > 23 || minute > 59 || second > 59 {
        return None;
    }
    Some(days_from_civil(year, month, day) * 86_400_000 + hour * 3_600_000 + minute * 60_000 + second * 1000 + milli)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn iso_times_round_trip() {
        for ms in [0, 1_765_000_000_123, 951_782_400_000, 4_102_444_799_999] {
            assert_eq!(parse_iso(&iso(ms)), Some(ms), "{ms}");
        }
        assert_eq!(iso(1_765_000_000_123), "2025-12-06T05:46:40.123Z");
        assert_eq!(parse_iso("2026-02-29T00:00:00.000Z"), None);
        assert_eq!(parse_iso("2026-12-12T10:00:00Z"), None);
        assert_eq!(parse_iso("2024-02-29T23:59:59.999Z"), Some(1_709_251_199_999));
    }

    #[test]
    fn ids_as_the_patterns_take_them() {
        assert!(looks_like_notebook_id("1-ABCDEF01-2345-4789-abcd-0123456789ab"));
        assert!(!looks_like_notebook_id("1-abcdef01-2345-4789-abcd-0123456789a"));
        assert!(looks_like_graph_id("0-1234567890abcdef"));
        assert!(looks_like_graph_id("1-0123456789!1-abcdef0123"));
        assert!(!looks_like_graph_id("1-0123456789!"));
        assert!(!looks_like_graph_id("1-012345678"));
        assert!(!looks_like_graph_id("1-0123456789!1-abcdef0123!1-0123456789"));
        assert!(!looks_like_graph_id("x-0123456789"));
    }

    #[test]
    fn quotes_come_off_as_normalize_ref_takes_them() {
        for (given, left) in [("'Work'", "Work"), ("\"Work", "Work"), ("Work'", "Work"), ("\"", ""), ("'\"", ""), ("''x''", "'x'"), ("x", "x"), ("", "")] {
            assert_eq!(normalize_ref(given), left, "{given}");
        }
    }

    #[test]
    fn web_addresses_as_the_pattern_takes_them() {
        for yes in ["http://x", "HTTPS://x", "https://", "Http://"] {
            assert!(is_web_address(yes), "{yes}");
        }
        for no in ["http:/x", "ftp://x", " https://x", "https:", "", "httpé://"] {
            assert!(!is_web_address(no), "{no}");
        }
    }

    #[test]
    fn names_lose_their_escapes() {
        assert_eq!(unescape_name(r"a\)b\\c\|d"), r"a)b\c|d");
        assert_eq!(unescape_name("a\\\nb\\"), "a\\\nb\\");
        assert_eq!(strip_one("Meetings.ONE"), "Meetings");
        assert_eq!(strip_one("é.one"), "é");
        assert_eq!(strip_one("one"), "one");
    }
}
