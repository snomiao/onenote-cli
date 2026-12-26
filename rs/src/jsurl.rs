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

/// `new URL(input).pathname`, for any address; `None` where `new URL` throws.
///
/// Not looked for is an IPv4 address or a Punycode label that the parser would
/// refuse, and, for a scheme that is not the web's, any mistake in the host:
/// the path is taken there.
pub fn pathname(input: &str) -> Option<String> {
    let text: String = input.trim_matches(|c: char| c <= ' ').chars().filter(|c| !matches!(c, '\t' | '\n' | '\r')).collect();
    let (scheme, rest) = text.split_once(':')?;
    let scheme = scheme.to_ascii_lowercase();
    if !scheme.starts_with(|c: char| c.is_ascii_alphabetic()) || !scheme.bytes().all(|b| b.is_ascii_alphanumeric() || matches!(b, b'+' | b'-' | b'.')) {
        return None;
    }
    // The schemes of the web take a backslash for a slash, and any number of
    // them in front of the host.
    let web = matches!(scheme.as_str(), "http" | "https" | "ws" | "wss" | "ftp");
    let rest = rest.split(['?', '#']).next().unwrap_or("");
    let rest = if web { rest.replace('\\', "/") } else { rest.to_string() };
    let path = match rest.strip_prefix("//") {
        _ if web => {
            let rest = rest.trim_start_matches('/');
            let (authority, path) = rest.split_at(rest.find('/').unwrap_or(rest.len()));
            if !is_authority(authority) {
                return None;
            }
            if path.is_empty() { "/" } else { path }
        }
        Some(rest) => &rest[rest.find('/').unwrap_or(rest.len())..],
        None if rest.starts_with('/') => &rest,
        // No path of segments: `onenote:https://...`.
        None => return Some(encode(&rest, |c| (c as u32) < 0x20 || (c as u32) > 0x7e)),
    };
    let mut segments: Vec<&str> = Vec::new();
    let mut parts = path.split('/').skip(1).peekable();
    while let Some(segment) = parts.next() {
        if !dot_segment(segment) {
            segments.push(segment);
            continue;
        }
        if segment.to_ascii_lowercase().replace("%2e", ".") == ".." {
            segments.pop();
        }
        if parts.peek().is_none() {
            segments.push("");
        }
    }
    Some(segments.iter().map(|segment| format!("/{}", encode(segment, |c| c == '^' || in_path_set(c)))).collect())
}

/// Whether `new URL` takes this between the slashes: credentials, a host and
/// a port.
fn is_authority(authority: &str) -> bool {
    let host = authority.rsplit_once('@').map_or(authority, |(_, host)| host);
    let (host, port) = match host.rsplit_once(':') {
        Some((host, port)) if !port.contains(']') => (host, port),
        _ => (host, ""),
    };
    let digits = port.trim_start_matches('0');
    if !port.bytes().all(|b| b.is_ascii_digit()) || !(digits.is_empty() || digits.parse::<u16>().is_ok()) {
        return false;
    }
    if let Some(address) = host.strip_prefix('[') {
        return address.strip_suffix(']').is_some_and(|address| address.parse::<std::net::Ipv6Addr>().is_ok());
    }
    let refused = |c: char| c <= ' ' || matches!(c, '#' | '%' | '/' | ':' | '<' | '>' | '?' | '@' | '[' | '\\' | ']' | '^' | '|' | '\x7f');
    decode_uri_component(host).is_some_and(|host| !host.is_empty() && !host.contains(refused))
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
    fn a_path_is_had_from_any_address() {
        for (address, path) in [
            ("https://h.example/Documents/C^2", "/Documents/C%5E2"),
            ("https://h.example/Documents/a#b", "/Documents/a"),
            ("https:\\\\h.example\\Documents\\a b?c", "/Documents/a%20b"),
            (" https://h.example/Docu\nments/a ", "/Documents/a"),
            ("https://h.example/x/../Documents/./a/%2E", "/Documents/a/"),
            ("https://h\u{e9}.example/a", "/a"),
            ("https://h_a.example/a", "/a"),
            ("https://u:p@h.example:8443/a", "/a"),
            ("https://[::1]:80/a", "/a"),
            ("https://h.example", "/"),
            ("onenote:https://h.example/Documents/a", "https://h.example/Documents/a"),
            ("onenote://h.example/Documents/a", "/Documents/a"),
        ] {
            assert_eq!(pathname(address).as_deref(), Some(path), "{address}");
        }
        for address in ["", "Documents/a", "/Documents/a", "1a:b", "https://", "https://a b/c", "https://a|b/c", "https://a%zz/c", "https://h:x/a", "https://h:65536/a", "https://[1]/a"] {
            assert_eq!(pathname(address), None, "{address}");
        }
    }

    /// Twenty thousand made-up web addresses, held against the bun at hand.
    #[test]
    fn a_path_is_the_runtimes() {
        const START: [&str; 14] = ["https://h.example", "https://h_x.example", "HTTPS:h", "http:\\\\h", "https:///h", "https://h\u{e9}.example", "https://u:p@h:8443", "https://a b", "https://h:65536", "https://h:00443", "https://h%41", " \n https://h", "https:", ""];
        const PART: [&str; 24] = ["/", "/", "/", "\\", "Documents", "Note books", "C^2", ".", "..", "%2e", "%2E.", "#", "?", "\t", "\n", " ", "\u{e9}", "\u{1f600}", "%20", "%zz", "{x}|`\"<>'", ":", "@", "\u{7f}"];
        let mut state = 20261225u64;
        let mut below = |n: usize| {
            state = state.wrapping_mul(6364136223846793005).wrapping_add(1442695040888963407);
            (state >> 33) as usize % n
        };
        let asked: Vec<String> = (0..20_000)
            .map(|_| {
                let mut address = START[below(START.len())].to_string();
                if below(8) > 0 {
                    address.push('/');
                }
                (0..below(9)).for_each(|_| address.push_str(PART[below(PART.len())]));
                address
            })
            .collect();
        let dir = std::env::temp_dir().join(format!("onenote-url-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        // NUL is in none of them, and a path never begins with "!".
        std::fs::write(dir.join("asked"), asked.join("\0")).unwrap();
        let script = r#"const fs = require("node:fs"); const path = (a) => { try { return new URL(a).pathname; } catch { return "!"; } }; fs.writeFileSync("answers", fs.readFileSync("asked", "utf8").split("\0").map(path).join("\0"));"#;
        let status = std::process::Command::new("bun")
            .args(["-e", script])
            .current_dir(&dir)
            .env_clear()
            .env("PATH", std::env::var_os("PATH").unwrap_or_default())
            .env("HOME", &dir)
            .envs(std::env::var_os("SystemRoot").map(|root| ("SystemRoot", root)))
            .status()
            .expect("bun, to compare with the runtime");
        assert!(status.success(), "{status}");
        let answers = std::fs::read_to_string(dir.join("answers")).unwrap();
        std::fs::remove_dir_all(&dir).unwrap();
        let answers: Vec<&str> = answers.split('\0').collect();
        assert_eq!(answers.len(), asked.len());
        let wrong: Vec<String> = asked
            .iter()
            .zip(answers)
            .map(|(address, theirs)| (address, theirs, pathname(address).unwrap_or("!".into())))
            .filter(|(_, theirs, ours)| theirs != ours)
            .map(|(address, theirs, ours)| format!("{address:?}: {theirs:?}, here {ours:?}"))
            .collect();
        assert!(wrong.is_empty(), "{} of them:\n{}", wrong.len(), wrong[..wrong.len().min(20)].join("\n"));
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
