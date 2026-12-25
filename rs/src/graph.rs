//! Microsoft Graph, asked as src/graph.ts asks it (`graphFetch`).
//!
//! Every request goes to the Graph address with the signed-in account's
//! token, as in the TypeScript. A 429 is asked again after the same waits
//! (up to five times); any other status that is not 2xx becomes the same
//! error, `Graph API <status>: <message>`.
//!
//! For a request that only reads (`get`, `text`, `download`), what is not
//! reproduced is `HandBack`: a connection that fails, a redirect (fetch
//! follows it), an answer that is not JSON where JSON is read, the two "5000
//! items" error codes (the TypeScript then asks OneDrive instead), proxies.
//! The JavaScript then asks Graph again from the start, so those requests are
//! made twice; none of them changes anything.
//!
//! A request that changes something (`change`) is made once. Nothing is
//! handed back after it has been sent, whatever the answer or without one:
//! the JavaScript would make the change again. It is made again only when the
//! answer says that it was not made: a 429, or a redirect to another address
//! of Graph's, which is followed as fetch follows it.

use std::collections::HashMap;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;

use crate::auth;
use crate::json::{self, Json};
use crate::jsurl;
use crate::login;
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
/// with an optional plain path and this is a parity run (rs/parity/graph.mjs),
/// otherwise Graph itself.
fn base() -> Result<String, HandBack> {
    match std::env::var("ONENOTE_GRAPH_BASE") {
        Ok(value) if taken(&value) && auth::in_test_home()? => Ok(value),
        Ok(_) | Err(std::env::VarError::NotPresent) => Ok(GRAPH.to_string()),
        Err(std::env::VarError::NotUnicode(_)) => Err(HandBack),
    }
}

/// `/^http:\/\/127\.0\.0\.1:[0-9]{1,5}(\/[A-Za-z0-9._~-]+)*$/.test(value)`
pub fn taken(value: &str) -> bool {
    value.strip_prefix("http://127.0.0.1:").is_some_and(|rest| {
        let digits = rest.bytes().take_while(u8::is_ascii_digit).count();
        let path = &rest[digits..];
        let plain = |segment: &str| !segment.is_empty() && segment.bytes().all(|b| b.is_ascii_alphanumeric() || b"._~-".contains(&b));
        (1..=5).contains(&digits) && (path.is_empty() || path.strip_prefix('/').is_some_and(|path| path.split('/').all(plain)))
    })
}

/// `parseInt(text, 10)`: `None` for NaN.
pub fn parse_int(text: &str) -> Option<f64> {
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

/// One answer, with the headers anything here reads. The body is `Err` when
/// the connection was lost on the way.
struct Answer {
    status: u16,
    /// Several of one name are joined as fetch joins them.
    retry_after: Option<String>,
    content_type: Option<String>,
    operation: Option<String>,
    location: Option<String>,
    /// Whether the server leaves the connection open for another request.
    kept: bool,
    body: Result<Vec<u8>, Lost>,
}

/// No answer, or half of one.
#[derive(Clone, Copy, Debug, PartialEq)]
enum Lost {
    /// Nothing listens there: the request was never sent.
    Refused,
    /// The connection was closed before the answer was complete.
    Closed,
    TimedOut,
    Other,
}

impl Lost {
    /// The message of the error bun's fetch throws (compared with 1.4.5 and
    /// 1.5.0, for a refused and a closed connection).
    fn message(self) -> &'static str {
        match self {
            Lost::Refused => "ECONNREFUSED: Unable to connect. Is the computer able to access the url?",
            Lost::Closed => "ECONNRESET: The socket connection was closed unexpectedly. For more information, pass `verbose: true` in the second argument to fetch()",
            Lost::TimedOut => "The operation timed out.",
            Lost::Other => "No answer from Microsoft Graph: the connection failed.",
        }
    }
}

/// The body as `res.text()` gives it, if that is plain: UTF-8 without a byte
/// order mark.
fn plain_text(body: Vec<u8>) -> Option<String> {
    String::from_utf8(body).ok().filter(|text| !text.starts_with('\u{feff}'))
}

/// `res.text()` of any body: the byte order mark goes, and what is not UTF-8
/// becomes U+FFFD.
fn any_text(body: &[u8]) -> String {
    String::from_utf8_lossy(body.strip_prefix(b"\xef\xbb\xbf").unwrap_or(body)).into_owned()
}

/// A downloaded media file.
pub struct Media {
    pub bytes: Vec<u8>,
    pub content_type: String,
}

/// What came of downloading a media file.
pub enum Download {
    Got(Media),
    /// `fetchAuthed` throws for this status: the message.
    Refused(String),
    /// No answer; the message would be the runtime's.
    Lost,
}

/// Set just before the first request that changes something at Microsoft is
/// sent. From then on the JavaScript must not be started any more: it would
/// make the change a second time.
static CHANGED: AtomicBool = AtomicBool::new(false);

/// Whether a request that changes something has been sent.
pub fn changed() -> bool {
    CHANGED.load(Ordering::SeqCst)
}

/// The answer to a request that changed something.
pub struct Done {
    status: u16,
    body: Result<Vec<u8>, Lost>,
    /// `res.headers.get("Operation-Location") ?? ""`
    pub operation: String,
}

impl Done {
    /// `res.json()`. It never hands back; about a body that is not JSON it
    /// says what bun would.
    pub fn json(&self) -> Res<Json> {
        let body = self.body.as_ref().map_err(|lost| Fail::Error(lost.message().into()))?;
        if body.is_empty() {
            // bun: an error for 204, null for any other status.
            return if self.status == 204 { Err(Fail::Error("Unexpected end of JSON input".into())) } else { Ok(Json::Null) };
        }
        let text = any_text(body);
        json::parse_any(&text).map_err(|_| Fail::Error(format!("JSON Parse error: {}", json::complaint(&text))))
    }
}

pub struct Graph {
    base: String,
    /// The access token, for as long as it is good.
    token: Mutex<Option<auth::Token>>,
    /// `siteIdCache`: the site ids looked up so far.
    sites: HashMap<String, String>,
    /// Whether a failure would be printed here. When it would go back to
    /// the JavaScript (on a narrow terminal, say), a 429 is handed back at
    /// once, so that its waits are not sat through twice.
    patient: bool,
    /// Whether Graph has answered anything yet.
    reached: AtomicBool,
    /// Whether the last answer `settle` read left its connection open, so
    /// that bun's fetch would use that one for the next request.
    kept: AtomicBool,
    #[cfg(feature = "net")]
    agent: ureq::Agent,
}

/// What to ask for, and how.
#[derive(Clone, Copy)]
struct Request<'a> {
    method: &'a str,
    url: &'a str,
    content_type: Option<&'a str>,
    body: Option<&'a str>,
}

impl Graph {
    pub fn new(patient: bool) -> Result<Graph, HandBack> {
        Ok(Graph {
            base: base()?,
            token: Mutex::new(None),
            sites: HashMap::new(),
            patient,
            reached: AtomicBool::new(false),
            kept: AtomicBool::new(false),
            #[cfg(feature = "net")]
            agent: agent(true),
        })
    }

    /// `getAccessToken()`, which every request starts with. The TypeScript
    /// reads the cache every time; the token kept here is the one it would
    /// find, until it is due to be refreshed.
    fn token(&self) -> Res<String> {
        // Requests may run side by side: one of them refreshes, the others
        // wait for what it gets.
        let mut held = self.token.lock().unwrap_or_else(|poisoned| poisoned.into_inner());
        if let Some(token) = held.as_ref().filter(|token| !token.stale() || login::unsaved()) {
            return Ok(token.secret.clone());
        }
        let token = match auth::config()? {
            auth::Config::Placeholder => return Err(Fail::Notice(auth::notice()?)),
            auth::Config::Client(client) => login::token(&client, self.patient),
        };
        match (token, held.as_ref()) {
            (Ok(token), _) => Ok(held.insert(token).secret.clone()),
            // After a change there is no way back, and this one is good for
            // some minutes yet.
            (Err(Fail::HandBack), Some(token)) if changed() => Ok(token.secret.clone()),
            (Err(Fail::Error(_)), Some(token)) if changed() && !login::unsaved() => Ok(token.secret.clone()),
            (Err(fail), _) => Err(fail),
        }
    }

    /// What `graphFetch(path)` asks: a path below the Graph address, or a
    /// whole address that Graph itself gave (`graphAddress` in
    /// src/graph-base.ts). The token goes with every request, so an address
    /// that is not Graph's is `None`, as is one jsurl.rs does not read.
    fn address(&self, path: &str) -> Option<String> {
        let whole = if path.starts_with("http") {
            let below = path.strip_prefix(GRAPH).filter(|rest| rest.starts_with('/'))?;
            format!("{}{below}", self.base)
        } else if path.is_empty() || path.starts_with('/') {
            format!("{}{path}", self.base)
        } else {
            return None;
        };
        // fetch sends what the URL parser makes of the text.
        let jsurl::Parsed::Url(url) = jsurl::parse(&whole) else { return None };
        let href = url.href();
        (href == self.base || href.starts_with(&format!("{}/", self.base))).then_some(href)
    }

    /// `(await graphFetch(path)).json()`
    pub fn get(&self, path: &str) -> Res<Json> {
        json::parse(&self.text(path)?).map_err(|_| Fail::HandBack)
    }

    /// `(await graphFetch(path)).text()`
    pub fn text(&self, path: &str) -> Res<String> {
        self.read("GET", path, None)
    }

    /// `(await graphFetch(path, { method: "POST", body })).json()`, for a
    /// POST that only asks (a search).
    pub fn ask(&self, path: &str, body: &str) -> Res<Json> {
        json::parse(&self.read("POST", path, Some(body))?).map_err(|_| Fail::HandBack)
    }

    /// `await getAccessToken()`
    pub fn sign_in(&self) -> Res<()> {
        self.token().map(drop)
    }

    fn read(&self, method: &str, path: &str, body: Option<&str>) -> Res<String> {
        let token = self.token()?;
        let url = self.address(path).ok_or(HandBack)?;
        let request = Request { method, url: &url, content_type: Some("application/json"), body };
        let mut answer = self.send(&request, &token).map_err(|_| HandBack)?;
        let mut attempt = 0;
        while attempt < 5 && answer.status == 429 {
            if !self.patient {
                return Err(Fail::HandBack);
            }
            wait(retry_delay(attempt, answer.retry_after.as_deref()).ok_or(HandBack)?);
            answer = self.send(&request, &token).map_err(|_| HandBack)?;
            attempt += 1;
        }
        let body = plain_text(answer.body.map_err(|_| HandBack)?).ok_or(HandBack)?;
        match answer.status {
            200..=299 => Ok(body),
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

    /// `graphFetch(path, { method, body })`: a request that changes
    /// something at Microsoft.
    ///
    /// `HandBack` only ever comes from before it is sent. Once it is, every
    /// outcome is one this binary reports, and `changed()` says so to
    /// everything that comes later. It is sent on a connection of its own, so
    /// that it cannot meet one the server has just closed.
    pub fn change(&self, method: &str, path: &str, body: Option<(&str, &str)>) -> Res<Done> {
        let token = self.token()?;
        let url = self.address(path).ok_or(HandBack)?;
        let request = Request { method, url: &url, content_type: Some(body.map_or("application/json", |(kind, _)| kind)), body: body.map(|(_, text)| text) };
        if cfg!(not(feature = "net")) {
            return Err(Fail::HandBack);
        }
        if !self.reached.load(Ordering::SeqCst) {
            reachable(&url)?;
        }
        crate::js_fallback::commit();
        CHANGED.store(true, Ordering::SeqCst);
        self.settle(&request, &token)
    }

    /// `(await graphFetch(url)).json()` after a change was made: the state
    /// of a copy. It never hands back.
    pub fn poll(&self, url: &str) -> Res<Json> {
        let token = self.token().map_err(|fail| if fail == Fail::HandBack { Fail::Error("The access token is gone.".into()) } else { fail })?;
        // Any address on Graph's own host, in whichever version of it.
        let own = url.starts_with("https://graph.microsoft.com/") && self.base == GRAPH;
        let Some(address) = (if own { Some(url.to_string()) } else { self.address(url) }) else {
            return Err(Fail::Error(format!("The copy was started, but its state is not at an address of Microsoft Graph: {url}")));
        };
        self.settle(&Request { method: "GET", url: &address, content_type: Some("application/json"), body: None }, &token)?.json()
    }

    /// Sends a request and reads its answer without ever handing back.
    fn settle(&self, request: &Request, token: &str) -> Res<Done> {
        let mut answer = self.follow(request, token)?;
        let mut attempt = 0;
        while attempt < 5 && answer.status == 429 {
            // A wait the timer does not take ends at once.
            wait(retry_delay(attempt, answer.retry_after.as_deref()).unwrap_or(1));
            answer = self.follow(request, token)?;
            attempt += 1;
        }
        let status = answer.status;
        match status {
            200..=299 => Ok(Done { status, body: answer.body, operation: answer.operation.unwrap_or_default() }),
            _ => {
                let body = answer.body.map_err(|lost| Fail::Error(lost.message().into()))?;
                Err(Fail::Status { status, message: any_error_text(&any_text(&body)) })
            }
        }
    }

    /// Sends a request and follows redirects as fetch does (compared with
    /// bun 1.4.5), but to addresses of Graph's only.
    fn follow(&self, request: &Request, token: &str) -> Res<Answer> {
        let mut request = *request;
        let mut url = request.url.to_string();
        for _ in 0..=MOST_REDIRECTS {
            let answer = self.once_more(&Request { url: &url, ..request }, token).map_err(|lost| Fail::Error(lost.message().into()))?;
            let to = match (answer.status, answer.location.as_deref()) {
                (301 | 302 | 303 | 307 | 308, Some(to)) if !to.is_empty() => to,
                _ => return Ok(answer),
            };
            url = self.redirected(&url, to).ok_or_else(|| Fail::Error(format!("Graph API {}: a redirect to an address that is not followed: {to}", answer.status)))?;
            let turns = match answer.status {
                301 | 302 => request.method == "POST",
                303 => request.method != "GET",
                _ => false,
            };
            if turns {
                request = Request { method: "GET", url: "", content_type: None, body: None };
            }
        }
        Err(Fail::Error("TooManyRedirects: The response redirected too many times. For more information, pass `verbose: true` in the second argument to fetch()".into()))
    }

    /// Where a redirect leads, if that is on the host the token is for:
    /// a whole address there, or a path from its root.
    fn redirected(&self, from: &str, to: &str) -> Option<String> {
        let jsurl::Parsed::Url(from) = jsurl::parse(from) else { return None };
        let origin = jsurl::Url { path: String::new(), query: None, ..from }.href();
        let whole = if to.starts_with('/') && !to.starts_with("//") { format!("{origin}{to}") } else { to.to_string() };
        let jsurl::Parsed::Url(url) = jsurl::parse(whole.split('#').next().unwrap_or(&whole)) else { return None };
        let href = url.href();
        href.starts_with(&format!("{origin}/")).then_some(href)
    }

    /// Sends a request. When the connection is closed without an answer, and
    /// it is one that was used before, bun's fetch asks once more by itself on
    /// a new one. For a request that only reads (the state of a copy) that is
    /// done here too: to give up there would tell the user that a copy
    /// failed that is on its way. (bun does it for a DELETE as well; here a
    /// change is sent once.)
    fn once_more(&self, request: &Request, token: &str) -> Result<Answer, Lost> {
        let used_before = self.kept.swap(false, Ordering::SeqCst);
        let answer = match self.send(request, token) {
            Err(Lost::Closed) if used_before && request.method == "GET" => self.send(request, token),
            answer => answer,
        }?;
        // fetch does not read what comes with a redirect, and gives such a
        // connection up.
        let read = answer.location.is_none() || matches!(&answer.body, Ok(body) if body.is_empty());
        self.kept.store(answer.kept && answer.body.is_ok() && read, Ordering::SeqCst);
        Ok(answer)
    }

    /// `fetchAuthed(resourceUrl)` and its body, for the address
    /// `normalizeOneNoteResourceUrl` made (one on graph.microsoft.com).
    pub fn download(&self, url: &str) -> Res<Download> {
        let token = self.token()?;
        let url = if self.base == GRAPH { url.to_string() } else { self.address(url).ok_or(HandBack)? };
        let request = Request { method: "GET", url: &url, content_type: None, body: None };
        let mut attempt = 0;
        let answer = loop {
            let Ok(answer) = self.send(&request, &token) else { return Ok(Download::Lost) };
            if attempt == 6 || !matches!(answer.status, 429 | 503 | 504) {
                break answer;
            }
            if !self.patient {
                return Err(Fail::HandBack);
            }
            wait(retry_delay(attempt, answer.retry_after.as_deref()).ok_or(HandBack)?);
            attempt += 1;
        };
        let Ok(bytes) = answer.body else { return Ok(Download::Lost) };
        match answer.status {
            200..=299 => Ok(Download::Got(Media { bytes, content_type: answer.content_type.unwrap_or_default() })),
            // fetch follows a redirect.
            100..=199 | 300..=399 => Err(Fail::HandBack),
            status => Ok(Download::Refused(format!("Graph API {status}: {}", any_text(&bytes)))),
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
    fn send(&self, request: &Request, token: &str) -> Result<Answer, Lost> {
        let mut built = ureq::http::Request::builder().method(request.method).uri(request.url).header("Authorization", format!("Bearer {token}"));
        if let Some(kind) = request.content_type {
            built = built.header("Content-Type", kind);
        }
        let sent = match request.body {
            Some(body) => built.body(body).map_err(|_| Lost::Other).and_then(|request| agent(false).run(request).map_err(lost)),
            None if request.method == "GET" => built.body(()).map_err(|_| Lost::Other).and_then(|request| self.agent.run(request).map_err(lost)),
            None => built.body(()).map_err(|_| Lost::Other).and_then(|request| agent(false).run(request).map_err(lost)),
        };
        let mut response = sent?;
        let header = |name: &str| {
            let values: Vec<String> = response.headers().get_all(name).iter().map(|value| String::from_utf8_lossy(value.as_bytes()).into_owned()).collect();
            (!values.is_empty()).then(|| values.join(", "))
        };
        self.reached.store(true, Ordering::SeqCst);
        let (retry_after, content_type, operation, location) = (header("retry-after"), header("content-type"), header("operation-location"), header("location"));
        let kept = !header("connection").is_some_and(|value| value.to_ascii_lowercase().contains("close"));
        let status = response.status().as_u16();
        let body = response.body_mut().with_config().limit(MAX_BODY).read_to_vec().map_err(lost);
        Ok(Answer { status, retry_after, content_type, operation, location, kept, body })
    }

    #[cfg(not(feature = "net"))]
    fn send(&self, _request: &Request, _token: &str) -> Result<Answer, Lost> {
        Err(Lost::Other)
    }
}

#[cfg(feature = "net")]
fn lost(error: ureq::Error) -> Lost {
    use std::io::ErrorKind;
    match error {
        ureq::Error::Io(error) => match error.kind() {
            ErrorKind::ConnectionRefused => Lost::Refused,
            ErrorKind::ConnectionReset | ErrorKind::ConnectionAborted | ErrorKind::BrokenPipe | ErrorKind::UnexpectedEof => Lost::Closed,
            _ => Lost::Other,
        },
        ureq::Error::Timeout(_) => Lost::TimedOut,
        _ => Lost::Other,
    }
}

fn wait(ms: u64) {
    std::thread::sleep(std::time::Duration::from_millis(ms));
}

/// The message `graphFetch` takes from an error answer, whatever the answer
/// is: for one that can no longer be handed back.
fn any_error_text(body: &str) -> String {
    let Ok(parsed) = json::parse_any(body) else { return body.to_string() };
    let error = match &parsed {
        Json::Null => return body.to_string(),
        parsed => parsed.prop_nullish("error").ok().flatten(),
    };
    match error.and_then(|error| error.prop_nullish("message").ok().flatten()) {
        None => body.to_string(),
        Some(message) => message.to_text(),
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

/// How many redirects bun's fetch follows.
const MOST_REDIRECTS: usize = 126;

/// Whether a connection to the host of `url` can be made at all. Asked before
/// the first request of a command when that one changes something: without a
/// network (no name server, no route) nothing has been sent yet, so the
/// command can still go to the JavaScript, which has the runtime's own words
/// for it.
fn reachable(url: &str) -> Result<(), HandBack> {
    use std::net::{TcpStream, ToSocketAddrs};
    let jsurl::Parsed::Url(url) = jsurl::parse(url) else { return Err(HandBack) };
    let port = url.port.unwrap_or(if url.scheme == "http" { 80 } else { 443 });
    let mut addresses = (url.host.as_str(), port).to_socket_addrs().map_err(|_| HandBack)?;
    addresses.any(|address| TcpStream::connect_timeout(&address, std::time::Duration::from_secs(10)).is_ok()).then_some(()).ok_or(HandBack)
}

/// Larger answers than this are left to the JavaScript.
#[cfg(feature = "net")]
const MAX_BODY: u64 = 256 * 1024 * 1024;

/// An HTTP client that does what `fetch` does for the plain case and nothing
/// of its own: no proxy from the environment (a machine with proxy variables
/// is handed back before this), no redirects followed (a redirect is handed
/// back), no status turned into an error. `keep_connections`: whether a
/// request may use a connection an earlier one left open.
#[cfg(feature = "net")]
fn agent(keep_connections: bool) -> ureq::Agent {
    let connections = if keep_connections { 16 } else { 0 };
    ureq::Agent::config_builder()
        .max_idle_connections(connections)
        .max_idle_connections_per_host(connections)
        .http_status_as_error(false)
        .max_redirects(0)
        .max_redirects_will_error(false)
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
    fn after_a_change_every_answer_has_a_message() {
        for (body, message) in [
            (r#"{"error":{"code":"x","message":"Gone"}}"#, "Gone"),
            (r#"{"error":{"message":{}}}"#, "[object Object]"),
            (r#"{"error":{"message":["a",null,[1,2]]}}"#, "a,,1,2"),
            (r#"{"error":{"message":"\ud800"}}"#, "\u{fffd}"),
            ("null", "null"),
            ("<html>", "<html>"),
            ("", ""),
        ] {
            assert_eq!(any_error_text(body), message, "{body}");
        }
        let done = |status: u16, body: &str| Done { status, body: Ok(body.as_bytes().to_vec()), operation: String::new() }.json();
        let error = |text: &str| Err(Fail::Error(text.to_string()));
        assert_eq!(done(204, ""), error("Unexpected end of JSON input"));
        assert_eq!(done(200, ""), Ok(Json::Null));
        assert_eq!(done(200, "<html>"), error("JSON Parse error: Unrecognized token '<'"));
        assert_eq!(done(200, " "), error("JSON Parse error: Unexpected EOF"));
        assert_eq!(done(200, "nope, no"), error("JSON Parse error: Unexpected identifier \"nope\""));
        assert_eq!(done(200, "\u{feff}{}"), Ok(Json::Obj(Default::default())));
    }

    /// A server that answers every request with `reply` (nothing: it closes
    /// the connection), and counts them.
    #[cfg(feature = "net")]
    fn counting(reply: &'static str) -> (Graph, std::sync::Arc<std::sync::atomic::AtomicUsize>) {
        use std::io::{Read, Write};
        let server = std::net::TcpListener::bind("127.0.0.1:0").unwrap();
        let mut graph = Graph::new(true).unwrap();
        graph.base = format!("http://{}", server.local_addr().unwrap());
        graph.token = Mutex::new(Some(auth::Token::new("parity-test".into(), u64::MAX)));
        let count = std::sync::Arc::new(std::sync::atomic::AtomicUsize::new(0));
        let seen = count.clone();
        std::thread::spawn(move || {
            for stream in server.incoming() {
                let mut stream = stream.unwrap();
                let (mut request, mut buffer) = (Vec::new(), [0u8; 4096]);
                while !request.windows(4).any(|end| end == b"\r\n\r\n") {
                    match stream.read(&mut buffer).unwrap_or(0) {
                        0 => break,
                        n => request.extend_from_slice(&buffer[..n]),
                    }
                }
                if !request.is_empty() {
                    seen.fetch_add(1, Ordering::SeqCst);
                }
                let _ = stream.write_all(reply.as_bytes());
            }
        });
        (graph, count)
    }

    /// Whatever comes back, or nothing: a change is sent once, and its
    /// failure is an error, never `HandBack`.
    #[cfg(feature = "net")]
    #[test]
    fn a_change_is_sent_once() {
        for method in ["POST", "PATCH", "DELETE"] {
            for reply in [
                "",
                "HTTP/1.1 500 X\r\ncontent-length: 2\r\nconnection: close\r\n\r\nno",
                "HTTP/1.1 503 X\r\nretry-after: 1\r\ncontent-length: 0\r\nconnection: close\r\n\r\n",
                "HTTP/1.1 302 X\r\nlocation: https://evil.example/\r\ncontent-length: 0\r\nconnection: close\r\n\r\n",
                "HTTP/1.1 307 X\r\ncontent-length: 0\r\nconnection: close\r\n\r\n",
                "HTTP/1.1 400 X\r\ncontent-length: 32\r\nconnection: close\r\n\r\n{\"error\":{\"code\":\"10008\"}}     ",
                "HTTP/1.1 400 X\r\ncontent-length: 32\r\nconnection: close\r\n\r\nhalf",
                "HTTP/1.1 garbage\r\n\r\n",
                "not HTTP at all",
            ] {
                let (graph, count) = counting(reply);
                let body = (method != "DELETE").then_some(("application/json", "{}"));
                let answer = graph.change(method, "/x", body);
                assert!(matches!(answer.map(|_| ()), Err(Fail::Error(_) | Fail::Status { .. })), "{method} {reply}");
                assert_eq!(count.load(Ordering::SeqCst), 1, "{method} {reply}");
                assert!(changed());
            }
        }
        // An address that is not Graph's is refused before anything is sent.
        let (graph, count) = counting("");
        assert_eq!(graph.change("POST", "https://evil.example/", None).map(|_| ()), Err(Fail::HandBack));
        assert_eq!(count.load(Ordering::SeqCst), 0);
    }

    /// Where nothing listens (as without a network), a change that would be
    /// the first request goes to the JavaScript, not sent and not promised.
    #[cfg(feature = "net")]
    #[test]
    fn a_first_change_needs_a_connection() {
        let mut graph = Graph::new(true).unwrap();
        graph.token = Mutex::new(Some(auth::Token::new("parity-test".into(), u64::MAX)));
        let port = std::net::TcpListener::bind("127.0.0.1:0").unwrap().local_addr().unwrap().port();
        graph.base = format!("http://127.0.0.1:{port}");
        assert_eq!(graph.change("POST", "/x", None).map(|_| ()), Err(Fail::HandBack));
        // No name server is asked for this one: a label has at most 63 letters.
        assert_eq!(reachable(&format!("https://{}.example/", "x".repeat(70))), Err(HandBack));
    }

    #[test]
    fn redirects_stay_on_the_host() {
        let graph = Graph::new(true).unwrap();
        let to = |to: &str| graph.redirected("https://graph.microsoft.com/v1.0/a?b=c", to);
        assert_eq!(to("/beta/x y#z").as_deref(), Some("https://graph.microsoft.com/beta/x%20y"));
        assert_eq!(to("https://graph.microsoft.com/v1.0/z?q=1").as_deref(), Some("https://graph.microsoft.com/v1.0/z?q=1"));
        for other in ["https://graph.microsoft.com.evil.example/", "//evil.example/", "http://graph.microsoft.com/v1.0", "https://graph.microsoft.com:444/", "https://a@graph.microsoft.com/", "/\\evil.example", "ftp://x/", "x", "/a/../b"] {
            assert_eq!(to(other), None, "{other}");
        }
    }

    #[test]
    fn the_token_goes_to_graph_only() {
        let mut graph = Graph::new(true).unwrap();
        graph.base = "http://127.0.0.1:7/v1.0".into();
        let at = |path: &str| graph.address(path);
        assert_eq!(at("/me/x y").as_deref(), Some("http://127.0.0.1:7/v1.0/me/x%20y"));
        assert_eq!(at("").as_deref(), Some("http://127.0.0.1:7/v1.0"));
        assert_eq!(at("https://graph.microsoft.com/v1.0/me?$skip=2").as_deref(), Some("http://127.0.0.1:7/v1.0/me?$skip=2"));
        for path in ["https://graph.microsoft.com/beta/me", "https://graph.microsoft.com/v1.0x/me", "https://evil.example/v1.0/me", "http://graph.microsoft.com/v1.0/me", "https://graph.microsoft.com/v1.0/../x", "me", "@evil.example/x"] {
            assert_eq!(at(path), None, "{path}");
        }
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
