//! `onenote search --online` (`searchPages` in src/graph.ts): Microsoft Graph
//! searches the text of whole sections, and OneDrive has the address each can
//! be opened at. `onenote open`: an item in the browser.

use crate::console::Console;
use crate::graph::{Fail, Graph, Res};
use crate::json::{self, js_trim, Json};
use crate::jsurl;
use crate::refs::Session;
use crate::regex::re;
use crate::render::encode_uri_component;
use crate::HandBack;

struct Hit {
    section: String,
    notebook: String,
    summary: String,
    file_path: String,
}

/// `object[key]`, `None` for undefined and null.
fn field<'a>(object: Option<&'a Json>, key: &str) -> Result<Option<&'a Json>, HandBack> {
    object.map_or(Ok(None), |object| object.prop_nullish(key).map_err(|_| HandBack))
}

/// Text, or `None`; the TypeScript goes on with other values in ways that
/// are not reproduced.
fn text(value: Option<&Json>) -> Result<Option<&str>, HandBack> {
    match value {
        None => Ok(None),
        Some(Json::Str(text)) => Ok(Some(text)),
        Some(_) => Err(HandBack),
    }
}

fn first(value: Option<&Json>) -> Result<Option<&Json>, HandBack> {
    match value {
        None => Ok(None),
        Some(Json::Arr(items)) => Ok(items.first().filter(|item| !matches!(item, Json::Null))),
        Some(_) => Err(HandBack),
    }
}

fn hits(data: &Json) -> Result<Vec<Hit>, HandBack> {
    if matches!(data, Json::Null) {
        return Err(HandBack);
    }
    let answer = first(field(Some(data), "value")?)?;
    let container = first(field(answer, "hitsContainers")?)?;
    let hits = match field(container, "hits")? {
        None => return Ok(Vec::new()),
        Some(Json::Arr(hits)) => hits,
        Some(_) => return Err(HandBack),
    };
    let mut out = Vec::new();
    for hit in hits {
        if matches!(hit, Json::Null) {
            return Err(HandBack);
        }
        let resource = field(Some(hit), "resource")?;
        let fields = field(resource, "fields")?;
        let summary = text(field(Some(hit), "summary")?)?.unwrap_or("").replace("<c0>", "**").replace("</c0>", "**").replace("<ddd/>", "...");
        let summary = re!(r"<[^>]*>", "g").put(&summary, "");
        let path = match field(fields, "path")? {
            Some(path) => Some(path),
            None => field(resource, "webUrl")?,
        };
        let file_path = text(path)?.unwrap_or("").to_string();
        let notebook = match re!(r"Documents\/(?:Notebooks\/)?([^/]+)\/", "").find(&file_path) {
            Some(found) => jsurl::decode_uri_component(found.group(1)).ok_or(HandBack)?,
            None => String::new(),
        };
        let section = match text(field(fields, "title")?)? {
            Some(title) => title.to_string(),
            None => {
                let name = text(field(resource, "name")?)?.unwrap_or("");
                name.strip_suffix(".one").unwrap_or(name).to_string()
            }
        };
        let summary = js_trim(&summary).to_string();
        if !summary.is_empty() {
            out.push(Hit { section, notebook, summary, file_path });
        }
    }
    Ok(out)
}

/// `resolveOneNoteUrl(filePath)`: where the file is not found in the user's
/// own OneDrive, its path.
fn address(graph: &Graph, file_path: &str) -> Res<String> {
    let as_it_is = || Ok(file_path.to_string());
    if file_path.is_empty() {
        return as_it_is();
    }
    let pathname = match jsurl::parse_page_address(file_path) {
        jsurl::Parsed::Url(url) => url.path,
        jsurl::Parsed::Invalid => return as_it_is(),
        jsurl::Parsed::Unsure => return Err(Fail::HandBack),
    };
    let Some(decoded) = jsurl::decode_uri_component(&pathname) else { return as_it_is() };
    let Some(found) = re!(r"Documents\/(.+)", "").find(&decoded) else { return as_it_is() };
    let encoded: Vec<String> = found.group(1).split('/').map(encode_uri_component).collect();
    match graph.get(&format!("/me/drive/root:/{}?$select=webUrl", encoded.join("/"))) {
        Ok(Json::Null) | Err(Fail::Error(_) | Fail::Status { .. }) => as_it_is(),
        Ok(item) => Ok(match text(field(Some(&item), "webUrl")?)? {
            Some(url) => url.split("&mobileredirect").next().unwrap_or("").to_string(),
            None => file_path.to_string(),
        }),
        Err(fail) => Err(fail),
    }
}

pub fn search(query: &str, session: &mut Session, console: &mut Console) -> Res<()> {
    let list = |items: &[&str]| Json::Arr(items.iter().map(|item| json::string(item)).collect());
    let request = json::object([
        ("entityTypes", list(&["listItem"])),
        ("query", json::object([("queryString", json::string(&format!("{query} FileExtension:one")))])),
        ("from", Json::Num(0.0)),
        ("size", Json::Num(25.0)),
        ("fields", list(&["title", "path", "parentLink", "spWebUrl"])),
    ]);
    let body = json::object([("requests", Json::Arr(vec![request]))]).compact();
    let hits = hits(&session.graph.ask("/search/query", &body)?)?;
    if hits.is_empty() {
        console.log("No results found.");
        return Ok(());
    }
    // All at once, as there; there are 25 at most.
    let graph = &session.graph;
    let addresses: Vec<Res<String>> = std::thread::scope(|scope| {
        let running: Vec<_> = hits.iter().map(|hit| scope.spawn(|| address(graph, &hit.file_path))).collect();
        running.into_iter().map(|thread| thread.join().unwrap_or(Err(Fail::HandBack))).collect()
    });
    for (hit, address) in hits.iter().zip(addresses) {
        let address = address?;
        console.log(&if hit.notebook.is_empty() { format!("# {}", hit.section) } else { format!("# {} ({})", hit.section, hit.notebook) });
        console.log(&format!("  {}", hit.summary));
        if !address.is_empty() {
            console.log(&format!("  {address}"));
        }
        console.log("");
    }
    console.log(&format!("{} results found.", hits.len()));
    Ok(())
}

/// `links.oneNoteWebUrl.href ?? links.oneNoteClientUrl.href`
fn link(item: &Json) -> Result<Option<String>, HandBack> {
    let links = field(Some(item), "links")?;
    let href = |name: &str| field(field(links, name)?, "href");
    let url = match href("oneNoteWebUrl")? {
        Some(url) => Some(url),
        None => href("oneNoteClientUrl")?,
    };
    Ok(text(url)?.map(str::to_string))
}

/// The command `open`. On Windows the TypeScript goes through cmd.exe, which
/// has its own way with the `&` in an address; the opening is left to it.
pub fn open(reference: &str, session: &mut Session, console: &mut Console) -> Res<()> {
    let segments = reference.split('/').filter(|s| !s.is_empty()).count();
    // (A page id has a `!` in it, so it is not one of these.)
    let graph_id = re!(r"^[0-9]-[0-9a-f-]{10,}$", "i").test(reference);
    let url = if reference.contains("://") {
        Some(reference.to_string())
    } else if graph_id && !reference.starts_with("1-") {
        return Err(Fail::Error("open with a raw 0-* ID is ambiguous (notebook or section). Use 'notebooks get' / 'sections get' to fetch the URL, or pass a path.".into()));
    } else {
        link(&match segments {
            _ if graph_id => session.get_page(reference)?,
            1 => session.get_notebook(reference)?,
            2 => session.get_section(reference)?,
            _ => session.get_page(reference)?,
        })?
    };
    let Some(url) = url.filter(|url| !url.is_empty()) else {
        return Err(Fail::Error(format!("Could not resolve URL for '{reference}'.")));
    };
    if cfg!(windows) {
        return Err(Fail::HandBack);
    }
    session.finish()?;
    let program = if cfg!(target_os = "macos") { "open" } else { "xdg-open" };
    // Where there is no such program nothing has happened yet.
    let mut opener = std::process::Command::new(program).arg(&url).stdin(std::process::Stdio::null()).spawn().map_err(|_| HandBack)?;
    crate::js_fallback::commit();
    let _ = opener.wait();
    console.log(&url);
    Ok(())
}
