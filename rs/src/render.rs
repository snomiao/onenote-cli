//! A OneNote page's HTML as Markdown, or as HTML with its media beside it
//! (src/read-render.ts), and the links in it led to where they are now (the
//! link resolver in src/index.ts).
//!
//! The patterns are the TypeScript's, in its order, run by an engine that
//! matches as JavaScript does (regex.rs).
//!
//! `HandBack` comes from what is not reproduced: an address jsurl.rs does
//! not read, a connection lost while media are downloaded, media on Windows.
//! Media already written by then are found by the JavaScript and left as they
//! are. In a command that writes as it goes (`Session::begin`) none of these
//! ends the page: the link or the image keeps the address it has, which is
//! what the TypeScript does with an image that is not to be had.

use std::collections::HashMap;
use std::path::Path;

use sha1::Digest as _;

use crate::graph::{Download, Fail, Graph, Res};
use crate::json::{js_trim, Json};
use crate::jsurl;
use crate::paths;
use crate::refs::Session;
use crate::regex::{expand, re, replace_closed, replace_text, to_last};
use crate::HandBack;

/// Where media go, and what links to them start from.
#[derive(Clone, Default)]
pub struct Assets {
    /// `assetDir`: `None` for `.onenote/assets` of the package, or
    /// ONENOTE_READ_ASSET_DIR.
    pub dir: Option<String>,
    /// `linkBaseDir`: `None` for the current directory.
    pub link_base: Option<String>,
}

fn decode_entities(text: &str) -> String {
    text.replace("&nbsp;", " ").replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", "\"").replace("&#39;", "'")
}

fn mark_strikethrough(html: &str) -> String {
    let html = replace_closed(&re!(r"<(?:s|strike|del)\b[^>]*>([\s\S]*?)<\/(?:s|strike|del)>", "gi"), html, &["</s>", "</strike>", "</del>"], |m| format!("~~{}~~", m.group(1)));
    replace_closed(&re!(r#"<span\b[^>]*text-decoration\s*:[^"';>]*line-through[^>]*>([\s\S]*?)<\/span>"#, "gi"), &html, &["</span>"], |m| format!("~~{}~~", m.group(1)))
}

fn attribute(tag: &str, name: &str) -> Option<String> {
    re!(&format!(r#"{name}=(["'])(.*?)\1"#), "i").find(tag).map(|m| m.group(2).to_string())
}

/// `extractAttr(tag, name) || undefined`
fn filled(tag: &str, name: &str) -> Option<String> {
    attribute(tag, name).filter(|value| !value.is_empty())
}

/// `decodeHtmlEntities(extractAttr(tag, name)?.trim() || otherwise)`
fn label(tag: &str, name: &str, otherwise: &str) -> String {
    let value = attribute(tag, name).unwrap_or_default();
    let value = js_trim(&value);
    decode_entities(if value.is_empty() { otherwise } else { value })
}

fn escape_markdown(text: &str) -> String {
    re!(r"[[\]\\]", "g").replace_all(text, |m| format!("\\{}", m.group(0)))
}

fn collapse(text: &str) -> String {
    re!(r"\s+", "g").put(text, " ")
}

// ── links ────────────────────────────────────────────────────────────────────

/// `encodeURIComponent(text)`
pub fn encode_uri_component(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for byte in text.bytes() {
        if byte.is_ascii_alphanumeric() || b"-_.!~*'()".contains(&byte) {
            out.push(byte as char);
        } else {
            out.push_str(&format!("%{byte:02X}"));
        }
    }
    out
}

struct LinkInfo {
    base_path: String,
    file: String,
    section_id: String,
    page_id: String,
    title: String,
}

/// `parseOneNoteHref(href)`; an error where decodeURIComponent throws.
fn parse_onenote_href(href: &str) -> Res<Option<LinkInfo>> {
    let Some(rest) = href.get(..8).filter(|start| start.eq_ignore_ascii_case("onenote:")).map(|_| &href[8..]) else { return Ok(None) };
    let (file, fragment) = rest.split_once('#').unwrap_or((rest, ""));
    let decode = |text: &str| jsurl::decode_uri_component(text).ok_or_else(|| Fail::Error("URI error".into()));
    let file = decode(file)?;
    let params: Vec<&str> = fragment.split('&').collect();
    let title = decode(params[0])?;
    // (Of all letters that are not ASCII, only the Kelvin sign is small an
    // ASCII one, and none of the names has a k.)
    let get = |key: &str| -> String {
        for param in &params {
            if param.get(..key.len() + 1).is_some_and(|start| start.eq_ignore_ascii_case(&format!("{key}="))) {
                return param[key.len() + 1..].to_string();
            }
        }
        String::new()
    };
    let id = |key: &str| get(key).replace(['{', '}'], "").to_lowercase();
    let (section_id, page_id) = (id("section-id"), id("page-id"));
    let base_path = get("base-path");
    if !crate::refs::is_web_address(&base_path) || file.is_empty() {
        return Ok(None);
    }
    Ok(Some(LinkInfo { base_path, file, section_id, page_id, title }))
}

/// `buildOneNoteWebUrl(info)`
fn onenote_web_url(info: &LinkInfo, base_path: &str) -> Option<String> {
    let inner = match (info.section_id.as_str(), info.page_id.as_str()) {
        ("", _) => return None,
        (section, "") => format!("({}|{section}/)", info.file),
        (section, page) => format!("({}|{section}/{}|{page}/)", info.file, info.title),
    };
    let encoded = re!(r"[()!*'~]", "g").replace_all(&encode_uri_component(&inner), |m| format!("%{:02X}", m.group(0).as_bytes()[0]));
    Some(format!("{base_path}?wd=target{encoded}"))
}

/// `resolveLinkHref(href)`
fn resolve_link(href: &str, session: &mut Session) -> Res<String> {
    let begun = session.graph.begun();
    // What the TypeScript would find out is not known; the link stays as it
    // would without it.
    let or_none = |found: Result<Option<String>, HandBack>| if begun { Ok(found.unwrap_or(None)) } else { found };
    if crate::refs::is_web_address(href) {
        return Ok(href.to_string());
    }
    let Some(info) = parse_onenote_href(href)? else { return Ok(href.to_string()) };
    if !info.page_id.is_empty() {
        if let Some(url) = or_none(synced_page(&session.package_root, &info.page_id))?.filter(|url| !url.is_empty()) {
            return Ok(url);
        }
    }
    if let Some(base) = or_none(current_notebook_base(&info.base_path, session))?.filter(|base| !base.is_empty() && *base != info.base_path) {
        if let Some(url) = onenote_web_url(&info, &base) {
            return Ok(url);
        }
    }
    Ok(onenote_web_url(&info, &info.base_path).unwrap_or_else(|| href.to_string()))
}

/// `lookupPageUrlByGuid(guid)`: the address of a page in the search index,
/// if `onenote sync` has made one.
fn synced_page(package_root: &Path, guid: &str) -> Result<Option<String>, HandBack> {
    let file = package_root.join(".onenote").join("search.db");
    match std::fs::symlink_metadata(&file) {
        Err(err) if err.kind() == std::io::ErrorKind::NotFound => return Ok(None),
        _ => {}
    }
    indexed_page(&file, guid)
}

#[cfg(any(target_os = "linux", target_os = "macos"))]
fn indexed_page(file: &Path, guid: &str) -> Result<Option<String>, HandBack> {
    use rusqlite::{types::Value, Connection, OpenFlags, OptionalExtension};
    crate::search::openable_by_the_runtime(file)?;
    let db = Connection::open_with_flags(file, OpenFlags::SQLITE_OPEN_READ_ONLY).map_err(|_| HandBack)?;
    let url: Option<Value> =
        db.query_row("SELECT web_url FROM pages WHERE page_guid = ? AND web_url IS NOT NULL LIMIT 1", [guid], |row| row.get(0)).optional().map_err(|_| HandBack)?;
    match url {
        None => Ok(None),
        Some(Value::Text(url)) => Ok(Some(url)),
        Some(_) => Err(HandBack),
    }
}

/// SQLite is not compiled in.
#[cfg(not(any(target_os = "linux", target_os = "macos")))]
fn indexed_page(_file: &Path, _guid: &str) -> Result<Option<String>, HandBack> {
    Err(HandBack)
}

/// `currentNotebookBaseUrl(staleBasePath)`: where the notebook of that name
/// is now.
fn current_notebook_base(stale: &str, session: &mut Session) -> Result<Option<String>, HandBack> {
    let path = match jsurl::parse_page_address(stale) {
        jsurl::Parsed::Url(url) => url.path,
        // `new URL` throws, and it is caught, as decoding is.
        jsurl::Parsed::Invalid => return Ok(None),
        jsurl::Parsed::Unsure => return Err(HandBack),
    };
    let Some(path) = jsurl::decode_uri_component(&path) else { return Ok(None) };
    let Some(name) = path.split('/').rfind(|segment| !segment.is_empty()) else { return Ok(None) };
    if let Some(known) = session.bases.get(name) {
        return Ok(known.clone());
    }
    let notebooks = match session.cached_notebooks(false) {
        Ok(notebooks) => notebooks,
        Err(Fail::HandBack) => return Err(HandBack),
        // Whatever Graph answers is caught, except that the program ends when
        // no client id is configured.
        Err(Fail::Notice(_)) => return Err(HandBack),
        Err(_) => Vec::new(),
    };
    let mut base = None;
    for notebook in &notebooks {
        // A null in the list would throw, and be caught.
        if notebook.prop("displayName").map_err(|_| HandBack)?.and_then(Json::as_str) != Some(name) {
            continue;
        }
        base = match notebook.prop("webUrl").map_err(|_| HandBack)? {
            Some(Json::Str(url)) if !url.is_empty() => match jsurl::parse_page_address(url) {
                jsurl::Parsed::Url(mut url) => {
                    url.query = None;
                    Some(url.href())
                }
                jsurl::Parsed::Invalid => None,
                jsurl::Parsed::Unsure => return Err(HandBack),
            },
            Some(url) if url.truthy() => return Err(HandBack),
            _ => None,
        };
        break;
    }
    session.bases.insert(name.to_string(), base.clone());
    Ok(base)
}

// ── media ────────────────────────────────────────────────────────────────────

/// `url.hostname` is graph.microsoft.com or below it, for an address that
/// jsurl.rs reads. `None` for one that `new URL` refuses.
fn graph_address(url: &str) -> Result<Option<jsurl::Url>, HandBack> {
    match jsurl::parse_page_address(url) {
        jsurl::Parsed::Url(address) => Ok(re!(r"(^|\.)graph\.microsoft\.com$", "i").test(&address.host).then_some(address)),
        jsurl::Parsed::Invalid => Ok(None),
        // Whatever it is, without that word in it it is none of a resource.
        jsurl::Parsed::Unsure if !url.chars().filter(|c| *c >= ' ').collect::<String>().to_ascii_lowercase().contains("resources") => Ok(None),
        jsurl::Parsed::Unsure => Err(HandBack),
    }
}

pub fn is_resource(url: &str) -> Result<bool, HandBack> {
    Ok(graph_address(url)?.is_some_and(|address| re!(r"\/onenote\/resources\/[^/]+\/(?:\$value|content)$", "i").test(&address.path)))
}

/// `normalizeOneNoteResourceUrl(url)`
fn canonical_resource(url: &str) -> Result<String, HandBack> {
    let mut address = graph_address(url)?.ok_or(HandBack)?;
    // The fragment, which jsurl.rs drops, would stay.
    if url.contains('#') {
        return Err(HandBack);
    }
    let path = re!(r"^\/v1\.0\/siteCollections\/([^/]+)\/onenote\/resources\/([^/]+)\/\$value$", "i")
        .replace_first(&address.path, |m| format!("/v1.0/sites/{}/onenote/resources/{}/content", m.group(1), m.group(2)));
    address.path = re!(r"(\/v1\.0\/(?:me|users\/[^/]+|groups\/[^/]+|sites\/[^/]+)\/onenote\/resources\/[^/]+)\/\$value$", "i").replace_first(&path, |m| format!("{}/content", m.group(1)));
    address.query = None;
    Ok(address.href())
}

fn extension(media_type: &str) -> String {
    match media_type.to_ascii_lowercase().as_str() {
        "image/jpeg" | "image/jpg" => "jpg".into(),
        "image/png" => "png".into(),
        "image/gif" => "gif".into(),
        "image/webp" => "webp".into(),
        "image/bmp" => "bmp".into(),
        "image/tiff" => "tiff".into(),
        "image/svg+xml" => "svg".into(),
        "application/pdf" => "pdf".into(),
        _ => match media_type.split('/').nth(1).map(|rest| rest.split(';').next().unwrap_or("")) {
            Some(subtype) if !subtype.is_empty() => subtype.chars().filter(char::is_ascii_alphanumeric).collect::<String>().to_ascii_lowercase(),
            _ => "bin".into(),
        },
    }
}

fn sniff(bytes: &[u8]) -> Option<&'static str> {
    if bytes.starts_with(&[0xff, 0xd8, 0xff]) {
        Some("image/jpeg")
    } else if bytes.len() >= 8 && bytes.starts_with(&[0x89, b'P', b'N', b'G']) {
        Some("image/png")
    } else if bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a") {
        Some("image/gif")
    } else if bytes.len() >= 12 && bytes.starts_with(b"RIFF") && &bytes[8..12] == b"WEBP" {
        Some("image/webp")
    } else if bytes.starts_with(b"%PDF") {
        Some("application/pdf")
    } else {
        None
    }
}

/// `sanitizeStem(text)`
fn stem(text: &str) -> String {
    let text = re!(r"[^a-zA-Z0-9._-]+", "g").put(text, "-");
    let text = re!(r"-+", "g").put(&text, "-");
    let mut text = re!(r"^-|-$", "g").put(&text, "");
    text.truncate(120);
    text
}

fn sha1_hex(text: &str) -> String {
    sha1::Sha1::digest(text.as_bytes()).iter().map(|byte| format!("{byte:02x}")).collect()
}

/// `toDisplayPath(path, baseDir)`
fn display_path(path: &str, assets: &Assets) -> Result<String, HandBack> {
    let relative = match &assets.link_base {
        Some(base) => paths::relative(base, path)?,
        None => paths::relative("", path)?,
    };
    Ok(match relative.as_str() {
        "" => ".".into(),
        relative if relative.starts_with("../") || relative.starts_with("./") => relative.into(),
        relative => format!("./{relative}"),
    })
}

/// What came of a media file: where it is, or the message of the error.
enum Cached {
    At { absolute: String, display: String },
    Failed(String),
}

/// `cacheOneNoteResource(url, mediaTypeHint, opts)`
fn cache_resource(url: &str, hint: Option<&str>, assets: &Assets, graph: &Graph, package_root: &Path) -> Res<Cached> {
    // Windows' paths have rules of their own.
    if cfg!(windows) {
        return Err(Fail::HandBack);
    }
    let dir = match &assets.dir {
        Some(dir) => dir.clone(),
        None => match std::env::var("ONENOTE_READ_ASSET_DIR") {
            Ok(dir) if !dir.is_empty() => dir,
            Err(std::env::VarError::NotUnicode(_)) => return Err(Fail::HandBack),
            // `import.meta.dir` is the real path.
            _ => {
                let root = std::fs::canonicalize(package_root).map_err(|_| HandBack)?;
                paths::join(root.to_str().ok_or(HandBack)?, ".onenote/assets")
            }
        },
    };
    std::fs::create_dir_all(&dir).map_err(|_| HandBack)?;
    let canonical = canonical_resource(url)?;
    let hash = sha1_hex(&canonical);
    // getResourceId
    let path = graph_address(&canonical)?.ok_or(HandBack)?.path;
    let id = re!(r"\/onenote\/resources\/([^/]+)\/(?:\$value|content)$", "i").find(&path).map_or_else(|| hash.clone(), |m| m.group(1).to_string());
    let name = stem(&format!("{id}-{}", &hash[..10]));
    let found = |extension: &str| -> Res<(String, Option<Cached>)> {
        let absolute = paths::join(&dir, &format!("{name}.{extension}"));
        let cached = match std::fs::metadata(&absolute) {
            Ok(_) => Some(Cached::At { display: display_path(&absolute, assets)?, absolute: absolute.clone() }),
            Err(_) => None,
        };
        Ok((absolute, cached))
    };
    let hint = hint.unwrap_or("");
    if let (_, Some(cached)) = found(&extension(hint))? {
        return Ok(cached);
    }
    let media = match graph.download(&canonical)? {
        Download::Got(media) => media,
        Download::Refused(message) => return Ok(Cached::Failed(message)),
        Download::Lost => return Err(Fail::HandBack),
    };
    let header = media.content_type.as_str();
    let kind = [hint, if header == "application/octet-stream" { "" } else { header }, sniff(&media.bytes).unwrap_or(""), header].into_iter().find(|kind| !kind.is_empty()).unwrap_or("application/octet-stream");
    let (absolute, cached) = found(&extension(kind))?;
    if let Some(cached) = cached {
        return Ok(cached);
    }
    std::fs::write(&absolute, &media.bytes).map_err(|_| HandBack)?;
    Ok(Cached::At { display: display_path(&absolute, assets)?, absolute })
}

/// `resolveResourceTargets(html, opts)`: for every address of an image or an
/// attachment, what to put in its place. The media are downloaded side by
/// side, as in the TypeScript, but each only once.
fn resource_targets(html: &str, assets: &Assets, session: &Session) -> Res<HashMap<String, String>> {
    let begun = session.graph.begun();
    let mut targets = HashMap::new();
    let mut wanted: Vec<(String, Option<String>)> = Vec::new();
    for tag in re!(r"<(img|object)\b[^>]*>", "gi").all(html) {
        let tag = tag.group(0);
        let (url, kind) = if re!(r"^<img\b", "i").test(tag) {
            (filled(tag, "data-fullres-src").or_else(|| filled(tag, "src")), filled(tag, "data-fullres-src-type").or_else(|| attribute(tag, "data-src-type")))
        } else {
            (filled(tag, "data"), attribute(tag, "type"))
        };
        let Some(url) = url else { continue };
        let kind = kind.filter(|kind| !kind.is_empty());
        if !is_resource(&url).or_else(|unsure| if begun { Ok(false) } else { Err(unsure) })? {
            targets.insert(url.clone(), url);
        } else if let Some((_, first)) = wanted.iter().find(|(other, _)| *other == url) {
            // Which of the two types names the file is a race there.
            if *first != kind && !begun {
                return Err(Fail::HandBack);
            }
        } else {
            wanted.push((url, kind));
        }
    }
    let (graph, package_root) = (&session.graph, session.package_root.as_path());
    for group in wanted.chunks(16) {
        let outcomes: Vec<Res<Cached>> = std::thread::scope(|scope| {
            let running: Vec<_> = group.iter().map(|(url, kind)| scope.spawn(move || cache_resource(url, kind.as_deref(), assets, graph, package_root))).collect();
            running.into_iter().map(|thread| thread.join().unwrap_or(Err(Fail::HandBack))).collect()
        });
        for ((url, _), outcome) in group.iter().zip(outcomes) {
            let target = match outcome {
                Ok(Cached::At { display, .. }) => display,
                // Caught: the address stays.
                Ok(Cached::Failed(_)) => url.clone(),
                Err(Fail::HandBack) if begun => url.clone(),
                Err(fail) => return Err(fail),
            };
            targets.insert(url.clone(), target);
        }
    }
    Ok(targets)
}

/// `renderResourceForRead(url)`: the title and the content.
pub fn resource(url: &str, session: &Session) -> Res<(String, String)> {
    match cache_resource(url, None, &Assets::default(), &session.graph, &session.package_root)? {
        Cached::Failed(message) => Err(Fail::Error(message)),
        Cached::At { absolute, display } => {
            let title = absolute.rsplit('/').next().unwrap_or("resource").to_string();
            let content = format!("![{}]({display})", escape_markdown(&title));
            Ok((title, content))
        }
    }
}

// ── tables ───────────────────────────────────────────────────────────────────

const SLOT: char = '\u{e000}';

fn find_table(html: &str, from: usize) -> Option<usize> {
    (from..html.len()).find(|at| html.as_bytes()[*at] == b'<' && starts_with_ci_at(html, *at, "<table"))
}

fn starts_with_ci_at(html: &str, at: usize, start: &str) -> bool {
    html.as_bytes().get(at..at + start.len()).is_some_and(|head| head.eq_ignore_ascii_case(start.as_bytes()))
}

/// Splits the text at its outermost tables: `other` gets the text between
/// them, `table` each table (to its end tag, or to the end of the text).
fn split_tables(html: &str, mut piece: impl FnMut(bool, &str)) {
    let mut i = 0;
    while i < html.len() {
        let Some(start) = find_table(html, i) else {
            piece(false, &html[i..]);
            return;
        };
        piece(false, &html[i..start]);
        let mut depth = 0i64;
        let mut j = start;
        while j < html.len() {
            if html.as_bytes()[j] != b'<' {
                j += 1;
            } else if starts_with_ci_at(html, j, "<table") {
                depth += 1;
                match html[j..].find('>') {
                    None => {
                        j = html.len();
                        break;
                    }
                    Some(close) => j += close + 1,
                }
            } else if starts_with_ci_at(html, j, "</table>") {
                depth -= 1;
                j += 8;
                if depth == 0 {
                    break;
                }
            } else {
                j += 1;
            }
        }
        piece(true, &html[start..j]);
        i = j;
    }
}

fn mask_tables(html: &str) -> (String, Vec<String>) {
    let mut slots = Vec::new();
    let mut out = String::new();
    split_tables(html, |table, text| {
        if table {
            out.push_str(&format!("{SLOT}TABLE{}{SLOT}", slots.len()));
            slots.push(text.to_string());
        } else {
            out.push_str(text);
        }
    });
    (out, slots)
}

fn fill_slots(text: &str, with: impl Fn(Option<usize>) -> String) -> String {
    re!("\u{e000}TABLE(\\d+)\u{e000}", "g").replace_all(text, |m| with(m.group(1).parse().ok()))
}

fn put_tables(text: &str, slots: &[String]) -> String {
    fill_slots(text, |n| n.and_then(|n| slots.get(n).cloned()).unwrap_or_default())
}

fn table_inside(table: &str) -> String {
    let table = re!(r"^<table\b[^>]*>", "i").replace_first(table, |_| String::new());
    re!(r"<\/table>\s*$", "i").replace_first(&table, |_| String::new())
}

fn table_rows(masked: &str) -> Vec<String> {
    re!(r"<tr\b[^>]*>([\s\S]*?)<\/tr>", "gi").all(to_last(masked, &["</tr>"]).0).iter().map(|m| m.group(1).to_string()).collect()
}

fn row_cells(row: &str) -> Vec<String> {
    re!(r"<t[hd]\b[^>]*>([\s\S]*?)<\/t[hd]>", "gi").all(to_last(row, &["</td>", "</th>"]).0).iter().map(|m| m.group(1).to_string()).collect()
}

/// `text.replace(/<pattern>/gi, "")`, for a pattern that ends with `end`.
fn without(text: &str, pattern: &str, end: &str) -> String {
    replace_closed(&re!(pattern, "gi"), text, &[end], |_| String::new())
}

fn strip_tags_inline(html: &str) -> String {
    let text = mark_strikethrough(html);
    let text = without(&text, r"<style[^>]*>[\s\S]*?<\/style>", "</style>");
    let text = without(&text, r"<script[^>]*>[\s\S]*?<\/script>", "</script>");
    let text = re!(r"<br\s*\/?>", "gi").put(&text, " ");
    let text = re!(r"<\/(p|div|li|h[1-6])>", "gi").put(&text, " ");
    let text = re!(r"<[^>]+>", "g").put(&text, "");
    decode_entities(js_trim(&collapse(&text)))
}

fn render_cell(cell: &str) -> String {
    let (masked, slots) = mask_tables(cell);
    let filled = |list: Vec<String>, by: &str| list.into_iter().filter(|text| !text.is_empty()).collect::<Vec<_>>().join(by);
    let flattened: Vec<String> = slots
        .iter()
        .map(|table| {
            let (masked, slots) = mask_tables(&table_inside(table));
            let rows = table_rows(&masked).iter().map(|row| filled(row_cells(row).iter().map(|cell| render_cell(&put_tables(cell, &slots))).collect(), " / ")).collect();
            filled(rows, " ; ")
        })
        .collect();
    let text = strip_tags_inline(&masked);
    let text = fill_slots(&text, |n| format!(" {} ", n.and_then(|n| flattened.get(n).cloned()).unwrap_or_default()));
    js_trim(&collapse(&text.replace('|', "\\|"))).to_string()
}

fn render_table(table: &str) -> String {
    let (masked, slots) = mask_tables(&table_inside(table));
    let row_html = table_rows(&masked);
    let mut rows: Vec<Vec<String>> = row_html.iter().map(|row| row_cells(row).iter().map(|cell| render_cell(&put_tables(cell, &slots))).collect()).collect();
    let Some(width) = rows.iter().map(Vec::len).max() else { return String::new() };
    for row in &mut rows {
        row.resize(width, String::new());
        for cell in row.iter_mut().filter(|cell| cell.is_empty()) {
            cell.push(' ');
        }
    }
    let header = if re!(r"<th\b", "i").test(&row_html[0]) && !re!(r"<td\b", "i").test(&row_html[0]) { rows.remove(0) } else { vec![" ".to_string(); width] };
    let mut lines = vec![format!("| {} |", header.join(" | ")), format!("| {} |", vec!["---"; width].join(" | "))];
    lines.extend(rows.iter().map(|row| format!("| {} |", row.join(" | "))));
    format!("\n\n{}\n\n", lines.join("\n"))
}

// ── pages ────────────────────────────────────────────────────────────────────

/// `renderHtmlForRead(html, options)`: `None` for `downloadAssets: false`.
pub fn markdown(html: &str, assets: Option<&Assets>, session: &mut Session) -> Res<String> {
    let targets = match assets {
        Some(assets) => resource_targets(html, assets, session)?,
        None => HashMap::new(),
    };
    let target = |url: &str| targets.get(url).filter(|target| !target.is_empty()).cloned().unwrap_or_else(|| url.to_string());
    let rendered = re!(r"<img\b[^>]*>", "gi").replace_all(html, |m| {
        let tag = m.group(0);
        match filled(tag, "data-fullres-src").or_else(|| filled(tag, "src")) {
            None => String::new(),
            Some(url) => format!("\n\n![{}]({})\n\n", escape_markdown(&label(tag, "alt", "image")), target(&url)),
        }
    });
    let rendered = re!(r"<object\b[^>]*>", "gi").replace_all(&rendered, |m| {
        let tag = m.group(0);
        match filled(tag, "data") {
            None => String::new(),
            Some(url) => format!("\n\n[{}]({})\n\n", escape_markdown(&label(tag, "data-attachment", "attachment")), target(&url)),
        }
    });

    // Links are taken out, and put back at the end.
    let mut links: Vec<(String, String)> = Vec::new();
    let rendered = replace_closed(&re!(r"<a\b[^>]*>[\s\S]*?<\/a>", "gi"), &rendered, &["</a>"], |m| {
        let whole = m.group(0);
        let open = re!(r"<a\b[^>]*>", "i").find(whole).map(|m| m.group(0).to_string()).unwrap_or_default();
        let inner = re!(r"^<a\b[^>]*>", "i").replace_first(whole, |_| String::new());
        let inner = re!(r"<\/a>\s*$", "i").replace_first(&inner, |_| String::new());
        let text = collapse(&decode_entities(&re!(r"<[^>]+>", "g").put(&inner, "")));
        let text = js_trim(&text).to_string();
        match filled(&open, "href") {
            None => text,
            Some(href) => {
                links.push((text, js_trim(&decode_entities(&href)).to_string()));
                format!("\u{e001}{}\u{e001}", links.len() - 1)
            }
        }
    });

    let mut tables = String::new();
    split_tables(&rendered, |table, text| if table { tables.push_str(&render_table(text)) } else { tables.push_str(text) });

    let mut text = mark_strikethrough(&tables);
    for (pattern, end) in [(r"<head\b[^>]*>[\s\S]*?<\/head>", "</head>"), (r"<style[^>]*>[\s\S]*?<\/style>", "</style>"), (r"<script[^>]*>[\s\S]*?<\/script>", "</script>")] {
        text = without(&text, pattern, end);
    }
    for (pattern, flags, with) in [
        (r"<br\s*\/?>", "gi", "\n"),
        (r"<\/p>", "gi", "\n\n"),
        (r"<\/div>", "gi", "\n"),
        (r"<\/h[1-6]>", "gi", "\n\n"),
        (r"<\/li>", "gi", "\n"),
        (r"<li[^>]*>", "gi", "- "),
        (r"<[^>]+>", "g", ""),
    ] {
        text = re!(pattern, flags).put(&text, with);
    }
    let text = decode_entities(&text);
    let lines: Vec<&str> = text.split('\n').map(|line| line.trim_start_matches([' ', '\t']).trim_end_matches(crate::json::is_js_whitespace)).collect();
    let text = re!(r"\n{3,}", "g").put(&lines.join("\n"), "\n\n");

    let mut urls = Vec::new();
    for (_, href) in &links {
        urls.push(resolve_link(href, session)?);
    }
    Ok(re!("\u{e001}(\\d+)\u{e001}", "g").replace_all(js_trim(&text), |m| {
        let Some(n) = m.group(1).parse::<usize>().ok().filter(|n| *n < links.len()) else { return String::new() };
        let url = &urls[n];
        let label = escape_markdown(if links[n].0.is_empty() { url } else { &links[n].0 });
        if re!(r"[()\s]", "").test(url) {
            format!("[{label}](<{url}>)")
        } else {
            format!("[{label}]({url})")
        }
    }))
}

/// `swapAttr(tag, from, to)`
fn swap(tag: &str, from: &str, to: &str) -> String {
    if from.is_empty() {
        return tag.to_string();
    }
    let tag = replace_text(tag, &format!("\"{from}\""), &format!("\"{to}\""));
    replace_text(&tag, &format!("'{from}'"), &format!("'{to}'"))
}

pub fn escape_attribute(text: &str) -> String {
    text.replace('&', "&amp;").replace('"', "&quot;").replace('<', "&lt;").replace('>', "&gt;")
}

/// `renderHtmlForExport(html, opts)`
pub fn html(html: &str, assets: &Assets, session: &mut Session) -> Res<String> {
    let targets = resource_targets(html, assets, session)?;
    let local = |url: Option<&String>| url.filter(|url| !url.is_empty()).and_then(|url| targets.get(url)).filter(|target| !target.is_empty());
    let out = re!(r"<img\b[^>]*>", "gi").replace_all(html, |m| {
        let tag = m.group(0);
        let (full, src) = (attribute(tag, "data-fullres-src"), attribute(tag, "src"));
        let Some(target) = local(full.as_ref().or(src.as_ref())) else { return tag.to_string() };
        let mut out = match src.as_deref().filter(|src| !src.is_empty()) {
            Some(src) => swap(tag, src, target),
            None => re!(r"<img\b", "i").replace_first(tag, |m| expand(&format!("<img src=\"{target}\""), tag, m.start, m.end)),
        };
        if let Some(full) = &full {
            out = swap(&out, full, target);
        }
        out
    });
    let out = re!(r"<object\b[^>]*>", "gi").replace_all(&out, |m| {
        let tag = m.group(0);
        let data = attribute(tag, "data");
        match (local(data.as_ref()), &data) {
            (Some(target), Some(data)) => swap(tag, data, target),
            _ => tag.to_string(),
        }
    });
    let mut resolved: HashMap<String, String> = HashMap::new();
    for m in re!(r"<a\b[^>]*>", "gi").all(&out) {
        if let Some(raw) = filled(m.group(0), "href") {
            if !resolved.contains_key(&raw) {
                let url = resolve_link(js_trim(&decode_entities(&raw)), session)?;
                resolved.insert(raw, url);
            }
        }
    }
    Ok(re!(r"<a\b[^>]*>", "gi").replace_all(&out, |m| {
        let tag = m.group(0);
        match filled(tag, "href").and_then(|raw| resolved.get(&raw).filter(|url| !url.is_empty()).map(|url| swap(tag, &raw, &escape_attribute(url)))) {
            Some(swapped) => swapped,
            None => tag.to_string(),
        }
    }))
}

/// `contentSha4(html)`
pub fn sha4(html: &str) -> String {
    sha2::Sha256::digest(html.as_bytes())[..2].iter().map(|byte| format!("{byte:02x}")).collect()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::json;

    #[test]
    fn pages_come_out_as_the_typescript_makes_them() {
        let dir = std::env::temp_dir();
        let file = dir.join(format!("onenote-cli-render-{}.txt", std::process::id()));
        let script = Path::new(env!("CARGO_MANIFEST_DIR")).join("parity").join("render.ts");
        let [count, seed] = [("ONENOTE_FUZZ", "20000"), ("ONENOTE_FUZZ_SEED", "1")].map(|(name, value)| std::env::var(name).unwrap_or(value.into()));
        let status = std::process::Command::new("bun").arg(&script).arg(&file).args([&count, &seed]).status().expect("bun, to run the TypeScript");
        assert!(status.success(), "{status}");
        let lines = std::fs::read_to_string(&file).unwrap();
        let _ = std::fs::remove_file(&file);
        let mut session = Session::new(&dir.join("no-package-here"), true).unwrap();
        // The notebook the links name is nowhere else now.
        session.bases.insert("Work".into(), None);
        let (mut same, mut left, mut different) = (0, 0, Vec::new());
        for line in lines.lines() {
            let Json::Arr(case) = json::parse(line).unwrap() else { panic!("{line}") };
            let [kind, input, expected] = [0, 1, 2].map(|at| case[at].as_str().unwrap());
            let made = match kind {
                "md" => Ok(crate::markdown::markdown_to_html(input)),
                "read" => markdown(input, None, &mut session),
                _ => super::html(input, &Assets::default(), &mut session),
            };
            match made {
                Err(Fail::HandBack) => left += 1,
                Ok(made) if made == expected => same += 1,
                made => different.push(format!("{kind} {input:?}\n  here       {made:?}\n  TypeScript {expected:?}")),
            }
        }
        println!("pages and Markdown: {same} come out as from the TypeScript, {left} left to it");
        assert!(different.is_empty(), "{} come out differently:\n{}", different.len(), different[..different.len().min(12)].join("\n"));
        assert!(left * 20 < same, "too few: {left} left to the TypeScript");
    }
}
