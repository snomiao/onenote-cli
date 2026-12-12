//! Microsoft Graph, asked as src/graph.ts asks it (`graphFetch`).
//!
//! Every request is a GET to the Graph address with the signed-in account's
//! token, as in the TypeScript. A 429 is asked again after the same waits
//! (up to five times); any other status that is not 2xx becomes the same
//! error, `Graph API <status>: <message>`. What is not reproduced is
//! `HandBack`: a connection that fails, a redirect (fetch follows it), an
//! answer that is not JSON where JSON is read, the two "5000 items" error
//! codes (the TypeScript then asks OneDrive instead), proxies.
//!
//! The JavaScript the binary hands back to asks Graph again from the start,
//! so a command handed back after its first requests makes those requests
//! twice. All of them read; none changes anything.

use std::collections::HashMap;

use crate::auth;
use crate::json::{self, Json};
use crate::jsurl;
use crate::HandBack;

/// Where Graph is (src/graph-base.ts).
const GRAPH: &str = "https://graph.microsoft.com/v1.0";

/// How a command that talks to Graph can end other than with its output.
#[derive(Debug, PartialEq)]
pub enum Fail {
    /// For the JavaScript to do.
    HandBack,
    /// The command throws an Error with this message: yargs prints the
    /// command's help and the message, and the exit code is 1.
    Error(String),
    /// `graphFetch` threw for a status that is not 2xx.
    Status { status: u16, message: String },
    /// createPca found the placeholder client id: this on stderr, exit code 1.
    Notice(String),
}

impl From<HandBack> for Fail {
    fn from(_: HandBack) -> Fail {
        Fail::HandBack
    }
}

impl Fail {
    /// The message of the Error the TypeScript throws, if it throws one.
    pub fn message(&self) -> Option<String> {
        match self {
            Fail::Error(message) => Some(message.clone()),
            Fail::Status { status, message } => Some(format!("Graph API {status}: {message}")),
            Fail::HandBack | Fail::Notice(_) => None,
        }
    }
}

pub type Res<T> = Result<T, Fail>;

/// `graphBase()`: ONENOTE_GRAPH_BASE when it is `http://127.0.0.1:<port>`
/// with an optional plain path, otherwise Graph itself. Only the parity
/// tests set it (rs/parity/graph.mjs).
fn base() -> Result<String, HandBack> {
    match std::env::var("ONENOTE_GRAPH_BASE") {
        Ok(value) if taken(&value) => Ok(value),
        Ok(_) | Err(std::env::VarError::NotPresent) => Ok(GRAPH.to_string()),
        Err(std::env::VarError::NotUnicode(_)) => Err(HandBack),
    }
}

/// `/^http:\/\/127\.0\.0\.1:[0-9]{1,5}(\/[A-Za-z0-9._~-]+)*$/.test(value)`
fn taken(value: &str) -> bool {
    value.strip_prefix("http://127.0.0.1:").is_some_and(|rest| {
        let digits = rest.bytes().take_while(u8::is_ascii_digit).count();
        let path = &rest[digits..];
        let plain = |segment: &str| !segment.is_empty() && segment.bytes().all(|b| b.is_ascii_alphanumeric() || b"._~-".contains(&b));
        (1..=5).contains(&digits) && (path.is_empty() || path.strip_prefix('/').is_some_and(|path| path.split('/').all(plain)))
    })
}

/// `parseInt(text, 10)`: `None` for NaN.
fn parse_int(text: &str) -> Option<f64> {
    let text = text.trim_start_matches(json::is_js_whitespace);
    let (negative, digits) = match text.as_bytes().first() {
        Some(b'-') => (true, &text[1..]),
        Some(b'+') => (false, &text[1..]),
        _ => (false, text),
    };
    let digits: String = digits.chars().take_while(char::is_ascii_digit).collect();
    if digits.is_empty() {
        return None;
    }
    let value: f64 = digits.parse().ok()?;
    Some(if negative { -value } else { value })
}

/// How long `graphFetch` waits before asking again after its `attempt`-th
/// 429 (from 0): the seconds of Retry-After when that is a positive number,
/// otherwise two seconds doubled each time, at most a minute. `None` where
/// the timer would not take the wait (more than 2^31 - 1 milliseconds).
fn retry_delay(attempt: u32, retry_after: Option<&str>) -> Option<u64> {
    let seconds = parse_int(retry_after.unwrap_or("0"));
    match seconds {
        Some(seconds) if seconds > 0.0 => {
            let ms = seconds * 1000.0;
            (ms <= 2_147_483_647.0).then_some(ms as u64)
        }
        _ => Some((2000u64 << attempt).min(60_000)),
    }
}

/// One answer: the status, the Retry-After headers joined as fetch joins
/// them, and the body if it is text the way `res.text()` would read it.
struct Answer {
    status: u16,
    retry_after: Option<String>,
    body: Option<String>,
}

pub struct Graph {
    base: String,
    token: Option<String>,
    /// `siteIdCache`: the site ids looked up so far.
    sites: HashMap<String, String>,
    /// Whether a failure would be printed here. When it would go back to
    /// the JavaScript (on a terminal, in another language), a 429 is handed
    /// back at once, so that its waits are not sat through twice.
    patient: bool,
    #[cfg(feature = "net")]
    agent: ureq::Agent,
}

impl Graph {
    pub fn new(patient: bool) -> Result<Graph, HandBack> {
        Ok(Graph {
            base: base()?,
            token: None,
            sites: HashMap::new(),
            patient,
            #[cfg(feature = "net")]
            agent: agent(),
        })
    }

    /// `getAccessToken()`, which every request starts with.
    fn token(&mut self) -> Res<String> {
        if let Some(token) = &self.token {
            return Ok(token.clone());
        }
        let token = match auth::config()? {
            auth::Config::Placeholder => return Err(Fail::Notice(auth::notice()?)),
            auth::Config::Client(client) => auth::Cache::read(&client)?.access_token()?,
        };
        self.token = Some(token.clone());
        Ok(token)
    }

    /// `(await graphFetch(path)).json()`
    pub fn get(&mut self, path: &str) -> Res<Json> {
        // Every path asked for here is one this crate puts together, from
        // the base on (the TypeScript would also take a whole URL, which no
        // ported command passes). The token goes to Graph, or to the
        // stand-in, and nowhere else: anything that would leave the base
        // goes back before it is sent.
        if !path.starts_with('/') {
            return Err(Fail::HandBack);
        }
        let token = self.token()?;
        // fetch sends what the URL parser makes of the text.
        let jsurl::Parsed::Url(url) = jsurl::parse(&format!("{}{path}", self.base)) else { return Err(Fail::HandBack) };
        let href = url.href();
        if !href.starts_with(&format!("{}/", self.base)) {
            return Err(Fail::HandBack);
        }
        let mut answer = self.send(&href, &token)?;
        let mut attempt = 0;
        while attempt < 5 && answer.status == 429 {
            if !self.patient {
                return Err(Fail::HandBack);
            }
            let delay = retry_delay(attempt, answer.retry_after.as_deref()).ok_or(HandBack)?;
            std::thread::sleep(std::time::Duration::from_millis(delay));
            answer = self.send(&href, &token)?;
            attempt += 1;
        }
        let body = answer.body.ok_or(HandBack)?;
        match answer.status {
            200..=299 => json::parse(&body).map_err(|_| Fail::HandBack),
            // fetch follows redirects; 1xx never gets here.
            100..=199 | 300..=399 => Err(Fail::HandBack),
            status => {
                let (code, message) = error_text(&body)?;
                if code == "10008" || code == "20102" {
                    return Err(Fail::HandBack);
                }
                Err(Fail::Status { status, message })
            }
        }
    }

    /// `resolveSiteId(siteRef)`
    pub fn site_id(&mut self, site_ref: &str) -> Res<String> {
        if let Some(id) = self.sites.get(site_ref) {
            return Ok(id.clone());
        }
        let site = self.get(&format!("/sites/{site_ref}?$select=id"))?;
        // `site.id`, put into later paths with a template literal.
        let id = match site.prop("id").map_err(|_| HandBack)? {
            Some(Json::Str(id)) => id.clone(),
            _ => return Err(Fail::HandBack),
        };
        self.sites.insert(site_ref.to_string(), id.clone());
        Ok(id)
    }

    #[cfg(feature = "net")]
    fn send(&self, url: &str, token: &str) -> Res<Answer> {
        let mut response = self
            .agent
            .get(url)
            .header("Authorization", &format!("Bearer {token}"))
            .header("Content-Type", "application/json")
            .call()
            .map_err(|_| HandBack)?;
        let status = response.status().as_u16();
        let values: Vec<String> = response
            .headers()
            .get_all("retry-after")
            .iter()
            .map(|value| value.to_str().map(str::to_string))
            .collect::<Result<_, _>>()
            .map_err(|_| HandBack)?;
        let retry_after = (!values.is_empty()).then(|| values.join(", "));
        let body = response
            .body_mut()
            .with_config()
            .limit(MAX_BODY)
            .read_to_vec()
            .ok()
            .and_then(|bytes| String::from_utf8(bytes).ok())
            .filter(|text| !text.starts_with('\u{feff}'));
        Ok(Answer { status, retry_after, body })
    }

    #[cfg(not(feature = "net"))]
    fn send(&self, _url: &str, _token: &str) -> Res<Answer> {
        Err(Fail::HandBack)
    }
}

/// The code and the message `graphFetch` takes from an error answer.
fn error_text(body: &str) -> Res<(String, String)> {
    let parsed = match json::parse(body) {
        Ok(parsed) => parsed,
        Err(json::ParseError::Syntax) => return Ok((String::new(), body.to_string())),
        Err(json::ParseError::Unsupported) => return Err(Fail::HandBack),
    };
    // `err.error?.code`: a TypeError for null, caught, and then the message
    // is the body.
    let Ok(error) = parsed.prop("error") else { return Ok((String::new(), body.to_string())) };
    let Some(Json::Obj(error)) = error else { return Ok((String::new(), body.to_string())) };
    let code = match error.get("code") {
        None | Some(Json::Null) => String::new(),
        Some(Json::Str(code)) => code.clone(),
        // Only compared with strings.
        Some(_) => String::new(),
    };
    let message = match error.get("message") {
        None | Some(Json::Null) => body.to_string(),
        Some(Json::Arr(_) | Json::Obj(_)) => return Err(Fail::HandBack),
        Some(value) => value.to_js_string().ok_or(HandBack)?,
    };
    Ok((code, message))
}

/// Larger answers than this are left to the JavaScript.
#[cfg(feature = "net")]
const MAX_BODY: u64 = 256 * 1024 * 1024;

/// An HTTP client that does what `fetch` does for the plain case and nothing
/// of its own: no proxy from the environment (a machine with proxy variables
/// is handed back before this), no redirects followed (a redirect is handed
/// back), no status turned into an error.
#[cfg(feature = "net")]
fn agent() -> ureq::Agent {
    ureq::Agent::config_builder()
        .http_status_as_error(false)
        .max_redirects(0)
        .proxy(None)
        .user_agent(concat!("onenote-cli/", env!("CARGO_PKG_VERSION")))
        // bun gives up on a silent server after five minutes.
        .timeout_global(Some(std::time::Duration::from_secs(300)))
        .build()
        .new_agent()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn retry_waits_as_graph_fetch_does() {
        assert_eq!(retry_delay(0, None), Some(2000));
        assert_eq!(retry_delay(1, None), Some(4000));
        assert_eq!(retry_delay(4, None), Some(32000));
        assert_eq!(retry_delay(5, None), Some(60000));
        assert_eq!(retry_delay(0, Some("3")), Some(3000));
        assert_eq!(retry_delay(0, Some(" 2.9 seconds")), Some(2000));
        assert_eq!(retry_delay(2, Some("0")), Some(8000));
        assert_eq!(retry_delay(0, Some("-4")), Some(2000));
        assert_eq!(retry_delay(0, Some("soon")), Some(2000));
        assert_eq!(retry_delay(0, Some("1, 7")), Some(1000));
        assert_eq!(retry_delay(0, Some("2147483")), Some(2_147_483_000));
        assert_eq!(retry_delay(0, Some("2147484")), None);
    }

    #[test]
    fn error_messages_as_graph_fetch_takes_them() {
        let text = |body: &str| error_text(body).map(|(code, message)| format!("{code}|{message}"));
        assert_eq!(text(r#"{"error":{"code":"itemNotFound","message":"Gone"}}"#), Ok("itemNotFound|Gone".into()));
        assert_eq!(text(r#"{"error":{"code":"x"}}"#), Ok(r#"x|{"error":{"code":"x"}}"#.into()));
        assert_eq!(text(r#"{"error":{"message":5}}"#), Ok("|5".into()));
        assert_eq!(text(r#"{"error":"nope"}"#), Ok(r#"|{"error":"nope"}"#.into()));
        assert_eq!(text("null"), Ok("|null".into()));
        assert_eq!(text("<html>"), Ok("|<html>".into()));
        assert_eq!(text(""), Ok("|".into()));
        assert_eq!(text(r#"{"error":{"message":{}}}"#), Err(Fail::HandBack));
    }

    #[test]
    fn the_base_is_taken_only_in_its_one_form() {
        for value in ["http://127.0.0.1:1", "http://127.0.0.1:8080/v1.0", "http://127.0.0.1:99999/a/b~c"] {
            assert!(taken(value), "{value}");
        }
        for value in ["", "https://127.0.0.1:1", "http://127.0.0.1", "http://127.0.0.1:", "http://127.0.0.1:123456", "http://127.0.0.1:1/", "http://127.0.0.1:1//x", "http://127.0.0.1:1/a b", "http://localhost:1", "http://127.0.0.1:1/v1.0\n", "http://127.0.0.1:1?x"] {
            assert!(!taken(value), "{value}");
        }
    }

    #[test]
    fn parse_int_reads_as_javascript_does() {
        assert_eq!(parse_int("12abc"), Some(12.0));
        assert_eq!(parse_int("\u{a0} +7"), Some(7.0));
        assert_eq!(parse_int("+-7"), None);
        assert_eq!(parse_int(" +7"), Some(7.0));
        assert_eq!(parse_int("-0"), Some(-0.0));
        assert_eq!(parse_int(""), None);
        assert_eq!(parse_int("0x10"), Some(0.0));
    }
}
