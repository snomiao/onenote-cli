//! What JavaScript makes of a URL, for the URLs the Graph commands meet.
//!
//! The TypeScript hands a URL string to `fetch` (which sends what the WHATWG
//! URL parser makes of it: spaces, quotes and non-ASCII percent-encoded, a
//! `#` cut off, a `\` turned into `/`, dot segments removed), reads
//! `new URL(href).pathname` and `.hostname`, and decodes with
//! `decodeURIComponent`. The parser is reproduced here only for the plain
//! shape: `http` or `https`, `//`, a host name of letters, digits, dots and
//! dashes, an optional port, a path and a query. Everything else is
//! `Unsure`, which the callers hand back to the JavaScript.

/// `new URL(input)`, as far as it is reproduced.
#[derive(Debug, PartialEq)]
pub enum Parsed {
    Url(Url),
    /// `new URL` throws.
    Invalid,
    /// Not reproduced here.
    Unsure,
}

#[derive(Debug, PartialEq)]
pub struct Url {
    /// `http` or `https`.
    pub scheme: String,
    /// `.hostname`: lower case.
    pub host: String,
    /// The port as written, when it is not the scheme's default.
    pub port: Option<u16>,
    /// `.pathname`, percent-encoded as the parser leaves it.
    pub path: String,
    /// The query without its `?`, percent-encoded as the parser leaves it.
    pub query: Option<String>,
}

impl Url {
    /// `.href` without a fragment.
    pub fn href(&self) -> String {
        let mut out = format!("{}://{}", self.scheme, self.host);
        if let Some(port) = self.port {
            out.push_str(&format!(":{port}"));
        }
        out.push_str(&self.path);
        if let Some(query) = &self.query {
            out.push('?');
            out.push_str(query);
        }
        out
    }
}

/// The path percent-encode set: C0 controls, space, `"`, `#`, `<`, `>`, `?`,
/// `` ` ``, `{`, `}`, and everything beyond ASCII.
fn in_path_set(c: char) -> bool {
    (c as u32) < 0x20 || matches!(c, ' ' | '"' | '#' | '<' | '>' | '?' | '`' | '{' | '}') || (c as u32) > 0x7e
}

/// The special-query percent-encode set: C0 controls, space, `"`, `#`, `'`,
/// `<`, `>`, and everything beyond ASCII.
fn in_query_set(c: char) -> bool {
    (c as u32) < 0x20 || matches!(c, ' ' | '"' | '#' | '\'' | '<' | '>') || (c as u32) > 0x7e
}

fn encode(text: &str, set: fn(char) -> bool) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        if set(c) {
            let mut buffer = [0u8; 4];
            for byte in c.encode_utf8(&mut buffer).bytes() {
                out.push_str(&format!("%{byte:02X}"));
            }
        } else {
            out.push(c);
        }
    }
    out
}

/// A path segment the parser would remove or fold (`.`, `..`, and their
/// percent-encoded spellings).
fn dot_segment(segment: &str) -> bool {
    let lower = segment.to_ascii_lowercase();
    matches!(lower.as_str(), "." | ".." | "%2e" | ".%2e" | "%2e." | "%2e%2e")
}

/// `new URL(input)` without its fragment, for `.hostname` and `.pathname`,
/// as far as it is reproduced.
pub fn parse_page_address(input: &str) -> Parsed {
    if input.chars().any(|c| (c as u32) < 0x20 || c == '\x7f' || c == '\\') {
        return Parsed::Unsure;
    }
    parse(input.split('#').next().unwrap_or(input))
}

/// `new URL(input)`, as far as it is reproduced: what fetch sends.
pub fn parse(input: &str) -> Parsed {
    // The parser strips C0 controls and spaces at either end and every tab
    // and line break inside; a fragment, a backslash (a slash to it) and
    // credentials are left to it as well.
    if input.chars().any(|c| (c as u32) < 0x20 || c == '\x7f' || c == '\\' || c == '#') || input.starts_with(' ') || input.ends_with(' ') {
        return Parsed::Unsure;
    }
    let Some(colon) = input.find(':') else { return Parsed::Unsure };
    let scheme = input[..colon].to_ascii_lowercase();
    if scheme != "http" && scheme != "https" {
        return Parsed::Unsure;
    }
    let Some(rest) = input[colon + 1..].strip_prefix("//") else { return Parsed::Unsure };
    let end = rest.find(['/', '?']).unwrap_or(rest.len());
    let (authority, rest) = rest.split_at(end);
    if authority.contains('@') {
        return Parsed::Unsure;
    }
    let (host, port) = match authority.split_once(':') {
        Some((host, port)) => (host, Some(port)),
        None => (authority, None),
    };
    if host.is_empty() {
        return Parsed::Invalid;
    }
    let labels: Vec<&str> = host.split('.').collect();
    if labels.iter().any(|label| label.is_empty() || !label.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'-')) {
        return Parsed::Unsure;
    }
    // A last label that is a number makes the host an IPv4 address, which has
    // rules of its own; only the one the parity tests' stand-in for Graph
    // listens on is taken, written as the parser writes it.
    let last = labels.last().expect("split gives one").to_ascii_lowercase();
    if host != "127.0.0.1" && (last.bytes().all(|b| b.is_ascii_digit()) || (last.starts_with("0x") && last[2..].bytes().all(|b| b.is_ascii_hexdigit()))) {
        return Parsed::Unsure;
    }
    let port = match port {
        None | Some("") => None,
        Some(port) if port.bytes().all(|b| b.is_ascii_digit()) && port.len() <= 5 => match port.parse::<u32>() {
            Ok(n) if n > 65535 => return Parsed::Invalid,
            Ok(n) if (scheme == "http" && n == 80) || (scheme == "https" && n == 443) => None,
            Ok(n) => Some(n as u16),
            Err(_) => return Parsed::Unsure,
        },
        Some(_) => return Parsed::Unsure,
    };
    let (path, query) = match rest.split_once('?') {
        Some((path, query)) => (path, Some(query)),
        None => (rest, None),
    };
    // Dot segments are removed; `^` is percent-encoded by the newer parsers
    // only (bun 1.4 does, Node 20 does not).
    if path.split('/').any(dot_segment) || path.contains('^') {
        return Parsed::Unsure;
    }
    let path = if path.is_empty() { "/".to_string() } else { encode(path, in_path_set) };
    Parsed::Url(Url { scheme, host: host.to_ascii_lowercase(), port, path, query: query.map(|query| encode(query, in_query_set)) })
}

/// `decodeURIComponent(text)`; `None` where it throws a URIError.
pub fn decode_uri_component(text: &str) -> Option<String> {
    if !text.contains('%') {
        return Some(text.to_string());
    }
    let bytes = text.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut at = 0;
    while at < bytes.len() {
        if bytes[at] == b'%' {
            let hex = bytes.get(at + 1..at + 3)?;
            let hex = std::str::from_utf8(hex).ok()?;
            out.push(u8::from_str_radix(hex, 16).ok().filter(|_| hex.bytes().all(|b| b.is_ascii_hexdigit()))?);
            at += 3;
        } else {
            out.push(bytes[at]);
            at += 1;
        }
    }
    // A sequence cut short, an overlong form, a surrogate: JavaScript throws
    // for each, as UTF-8 validation refuses each.
    String::from_utf8(out).ok()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn url(text: &str) -> Url {
        match parse(text) {
            Parsed::Url(url) => url,
            other => panic!("{text}: {other:?}"),
        }
    }

    #[test]
    fn serializes_as_fetch_sends_it() {
        assert_eq!(
            url("https://graph.microsoft.com/v1.0/sites/x/onenote/sections?$filter=displayName eq 'A \"b\" <c>'&$top=50").href(),
            "https://graph.microsoft.com/v1.0/sites/x/onenote/sections?$filter=displayName%20eq%20%27A%20%22b%22%20%3Cc%3E%27&$top=50"
        );
        assert_eq!(url("http://127.0.0.1:8080/v1.0/me/a b/é").href(), "http://127.0.0.1:8080/v1.0/me/a%20b/%C3%A9");
        assert_eq!(url("HTTPS://Contoso.SharePoint.com:443/a%2Fb/{x}?q=é").href(), "https://contoso.sharepoint.com/a%2Fb/%7Bx%7D?q=%C3%A9");
        assert_eq!(url("https://h.example").path, "/");
        assert_eq!(url("https://h.example?x").path, "/");
        assert_eq!(url("http://h.example:80/x").port, None);
        assert_eq!(url("https://h.example:8443/x").port, Some(8443));
        assert_eq!(url("https://h.example/100%/x").path, "/100%/x");
        assert_eq!(url("http://127.0.0.1:41234/v1.0/me/onenote/notebooks?$top=1").href(), "http://127.0.0.1:41234/v1.0/me/onenote/notebooks?$top=1");
        assert_eq!(url("https://h.example/a?b^c").href(), "https://h.example/a?b^c");
        match parse_page_address("https://Contoso.sharepoint.com/sites/x/a b#c?d") {
            Parsed::Url(url) => assert_eq!((url.host.as_str(), url.path.as_str(), url.query), ("contoso.sharepoint.com", "/sites/x/a%20b", None)),
            other => panic!("{other:?}"),
        }
    }

    #[test]
    fn leaves_what_it_does_not_reproduce() {
        for text in ["https://h/#x", "https://h\\x", "https://u@h/", "https://h/./x", "https://h/a/../x", "https://h/%2E%2e/x", "https://1.2.3.4/", "https://h.0x10/", "https://h.example/a\tb", " https://h/", "https://h.example/a^b", "http://127.0.0.2/", "http://10.0.0.1/", "ftp://h/", "onenote:https://h/x", "https://hé.example/", "https://h:x/"] {
            assert_eq!(parse(text), Parsed::Unsure, "{text}");
        }
        assert_eq!(parse("https:///x"), Parsed::Invalid);
        assert_eq!(parse("https://h:65536/"), Parsed::Invalid);
    }

    #[test]
    fn decodes_as_javascript_does() {
        assert_eq!(decode_uri_component("a%20b%2Fc%7B").as_deref(), Some("a b/c{"));
        assert_eq!(decode_uri_component("%C3%A9%e2%82%ac").as_deref(), Some("é€"));
        assert_eq!(decode_uri_component("é%41").as_deref(), Some("éA"));
        for bad in ["%", "%4", "%zz", "%C3", "%C3%28", "%C0%AF", "%ED%A0%80", "%F4%90%80%80", "%C3é", "%+1"] {
            assert_eq!(decode_uri_component(bad), None, "{bad}");
        }
    }
}
