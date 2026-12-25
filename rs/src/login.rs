//! A new access token from Microsoft's sign-in service, as MSAL gets one for
//! `getAccessToken()` in src/auth.ts (`acquireTokenSilent`, then
//! `deviceCodeFlow`).
//!
//! When the access token in the cache has expired, the refresh token is
//! traded in for a new one, and what the service answers is written into the
//! cache. The service may answer with a new refresh token and stop taking the
//! old one. So once that request is sent, the command must not go to the
//! JavaScript any more, which would read the old one from the file, until
//! the new one is in the file (`unsaved`). Everything that can hand back is
//! settled before: the refresh token, the file and the disk (persist.rs), and
//! that an error can be printed here.
//!
//! Therefore a refusal ends here too. The TypeScript then starts the
//! device-code sign-in: it shows a code to be typed in at Microsoft's site,
//! and asks the service every few seconds whether that was done. So does
//! this. Both leave the cache alone when it comes to nothing.
//!
//! `sign_in` is `onenote auth login`: the browser signs in and comes back with
//! a code (loopback.rs), which is traded in for tokens. All that can hand back
//! is settled before the address is shown: from then on the user is busy with
//! this sign-in, and must not be sent to do it again.
//!
//! The requests go to one fixed address, https://login.microsoftonline.com
//! (`LOGIN`), over TLS, follow no redirect, and are the ones msal-node 2.16
//! sends, field by field (rs/parity/graph.mjs writes them down and the cases
//! compare). No token is ever in a message, an argument or the environment.

use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;
use std::time::Duration;

use crate::auth::{self, Cache, Found, Held, Token};
use crate::console::{self, Console, Errors};
use crate::graph::{Fail, Res};
use crate::json::{self, Json, Object};
use crate::loopback::{self, Loopback};
use crate::persist::{self, Keeper, Shield};
use crate::render::encode_uri_component;
use crate::HandBack;

/// Where the sign-in service is, and what is below it.
const LOGIN: &str = "https://login.microsoftonline.com";
const TOKEN: &str = "/common/oauth2/v2.0/token";
const DEVICE_CODE: &str = "/common/oauth2/v2.0/devicecode";
const AUTHORIZE: &str = "/common/oauth2/v2.0/authorize";

/// The version of @azure/msal-node whose requests these are (bun.lock).
const MSAL_NODE: &str = "2.16.3";

/// How long the code may take to reach the clipboard. The TypeScript waits
/// without an end. On Windows clipboardy starts PowerShell, which takes half a
/// second as a rule, but 12 in the bare environment of a parity case, and
/// more on a busy machine.
const COPYING: Duration = Duration::from_secs(100);

/// `ApiId` of msal-node: what the service is told the program has called.
const SILENT: &str = "62";
const DEVICE: &str = "671";
const BY_CODE: &str = "871";

/// Set from just before a refresh token (or a device code) is sent until
/// what came for it is in the cache file.
static UNSAVED: AtomicBool = AtomicBool::new(false);

/// Whether the cache file may be out of date: the JavaScript must not be
/// started, as it would go by the file.
pub fn unsaved() -> bool {
    UNSAVED.load(Ordering::SeqCst)
}

/// What a command ends with that could not be finished here, where it can no
/// longer be handed back.
pub const STOPPED: &str = "The sign-in was renewed or refused while this command ran, and the command cannot go on from here. Run it again.";

/// A text the command prints on stderr before it asks for a token, so that
/// it stays before the message of a sign-in (see `say_first`).
static FIRST: Mutex<Option<String>> = Mutex::new(None);

/// Has `text` printed before the message of a device-code sign-in, if there
/// is one. `take_first` gives it back if it was not needed.
pub fn say_first(text: &str) {
    *FIRST.lock().unwrap_or_else(|poisoned| poisoned.into_inner()) = Some(text.to_string());
}

pub fn take_first() -> Option<String> {
    FIRST.lock().unwrap_or_else(|poisoned| poisoned.into_inner()).take()
}

/// `loginBase()`: ONENOTE_LOGIN_BASE in the form ONENOTE_GRAPH_BASE has (only
/// `http://127.0.0.1:<port>`) in a parity run, otherwise the service itself.
fn base() -> Result<String, HandBack> {
    match std::env::var("ONENOTE_LOGIN_BASE") {
        Ok(value) if crate::graph::taken(&value) && auth::in_test_home()? => Ok(value),
        Ok(_) | Err(std::env::VarError::NotPresent) => Ok(LOGIN.to_string()),
        Err(std::env::VarError::NotUnicode(_)) => Err(HandBack),
    }
}

/// `getAccessToken()`. `printable`: whether an error of the command would be
/// printed here; without that no request is made.
pub fn token(client: &str, printable: bool) -> Res<Token> {
    let mut cache = Cache::read(client);
    // What a killed command has left may be all that still works, or belong to
    // somebody who has signed out: taking the lock looks after it.
    if persist::leftover(&auth::cache_path()?) && !cache.as_ref().is_ok_and(|cache| matches!(cache.access_token(), Ok(Found::Good(_)))) {
        drop(Keeper::open(&auth::cache_path()?, persist::LOCK_TIMEOUT, console::errors().ok())?);
        cache = Cache::read(client);
    }
    let cache = cache?;
    if let Found::Good(token) = cache.access_token()? {
        return Ok(token);
    }
    if !printable || cfg!(not(feature = "net")) {
        return Err(Fail::HandBack);
    }
    let errors = console::errors()?;
    let service = Service { base: base()?, client: client.to_string() };
    cache.refresh_token()?;

    let path = auth::cache_path()?;
    let mut keeper = Keeper::open(&path, persist::LOCK_TIMEOUT, Some(errors))?;
    // Another command may have refreshed it while this one waited for the
    // lock.
    let cache = Cache::read(client)?;
    let why = match cache.access_token()? {
        Found::Good(token) => return Ok(token),
        Found::Stale(why) => why,
    };
    let (secret, home) = cache.refresh_token()?;
    let (secret, home) = (secret.to_string(), home.to_string());
    keeper.prepare()?;

    let shield = Shield::new();
    let asked_at = auth::now();
    let id = guid()?;
    UNSAVED.store(true, Ordering::SeqCst);
    let refused = match service.refresh(&id, &secret, &home, why, &shield) {
        Reply::Tokens(answer) => {
            let token = keep(&mut keeper, &path, client, cache, &answer, asked_at, Some(&home), errors);
            drop(keeper);
            drop(shield);
            return token;
        }
        Reply::Refused { name, .. } => name,
        Reply::Lost => "network_error".to_string(),
    };
    drop(keeper);
    drop(shield);
    service.device_code(&path, cache, &Refusal { id, error: refused }, errors)
}

/// `onenote auth login`: another account signs in, in the browser.
pub fn sign_in(console: &mut Console) -> Res<()> {
    let errors = console::errors()?;
    let client = match auth::config()? {
        auth::Config::Placeholder => return Err(Fail::Notice(auth::notice()?)),
        auth::Config::Client(client) => client,
    };
    if cfg!(not(feature = "net")) {
        return Err(Fail::HandBack);
    }
    let path = auth::cache_path()?;
    if persist::leftover(&path) {
        drop(Keeper::open(&path, persist::LOCK_TIMEOUT, Some(errors))?);
    }
    let cache = Cache::read(&client)?;
    let service = Service { base: base()?, client };
    // Whether what comes can be saved. The lock is let go again: other
    // commands go on while the user signs in.
    if path.parent().is_some_and(|dir| dir.is_dir()) {
        Keeper::open(&path, persist::LOCK_TIMEOUT, Some(errors))?.prepare()?;
    }
    let mut random = [0u8; 33];
    getrandom::getrandom(&mut random).map_err(|_| HandBack)?;
    let verifier = auth::to_base64url(&random);
    let (state, id, request) = (guid()?, guid()?, guid()?);
    let mut browser = Loopback::bind().map_err(|_| HandBack)?;

    // From here on the user is asked to sign in.
    crate::js_fallback::commit();
    UNSAVED.store(true, Ordering::SeqCst);
    console.live();
    let accounts = cache.accounts();
    if !accounts.is_empty() {
        console.log(&format!("Already logged in ({} account{}):", accounts.len(), if accounts.len() > 1 { "s" } else { "" }));
        for account in accounts {
            console.log(&format!("  - {}", account.username));
        }
        console.log("Adding another account...\n");
    }
    say(errors, "Opening browser for sign-in...");
    browser.serve(&state);
    let redirect = format!("http://localhost:{}", browser.port);
    let address = service.authorize_address(&redirect, &id, &verifier, &state);
    loopback::open_browser(&address);
    say(
        errors,
        &format!(
            "\nIf your browser didn't open, visit:\n  {address}\n\nAfter signing in you'll be redirected to {redirect}/?code=...\nIf that page fails to load (e.g. the CLI runs on a remote server / VPS),\ncopy the full URL from the browser's address bar and paste it here, then press Enter:"
        ),
    );
    browser.read_input(move || say(errors, "Couldn't find a code in that input \u{2014} paste the full redirect URL."));
    let back = browser.wait();
    // Every redirect of this sign-in carries its state, a refusal too.
    if back.state.as_deref() != Some(state.as_str()) {
        return Err(Fail::Error("Sign-in failed \u{2014} state mismatch (stale or foreign redirect URL)".into()));
    }
    if let Some(error) = back.error {
        return Err(Fail::Error(format!("Sign-in failed \u{2014} {error}")));
    }
    let code = back.code.unwrap_or_default();

    // The lock and the room first: the code can be traded in only once.
    if let Some(dir) = path.parent() {
        let _ = std::fs::create_dir_all(dir);
    }
    let again = |fail: Fail| if fail == Fail::HandBack { Fail::Error(format!("The sign-in cannot be saved in {}. Run the command again.", path.display())) } else { fail };
    let mut keeper = Keeper::open(&path, persist::LOCK_TIMEOUT, Some(errors)).map_err(|HandBack| again(Fail::HandBack))?;
    keeper.prepare().map_err(again)?;
    let shield = Shield::new();
    let asked_at = auth::now();
    let answer = service.trade(&code, &redirect, &request, &verifier, &shield).ok_or_else(|| Fail::Error("network_error: Network request failed".into()))?;
    let tokens = match tokens(answer) {
        Reply::Tokens(tokens) => tokens,
        Reply::Refused { message, .. } => return Err(Fail::Error(message)),
        Reply::Lost => return Err(Fail::Error("network_error: Network request failed".into())),
    };
    if auth::unreadable_id_token(&tokens) {
        return Err(Fail::Error("token_parsing_error: Token cannot be parsed".into()));
    }
    // (No account is known in there, so none is missing.)
    let mut fresh = Cache::empty(&service.client);
    let _ = fresh.store(&tokens, asked_at, None);
    keeper
        .settle_anyway(|| match held(&service.client) {
            Held::Cache(cache) => Ok(Some(cache.with(&fresh))),
            Held::Gone | Held::Damaged => Ok(Some(Cache::empty(&service.client).with(&fresh))),
            Held::Closed(why) => Err(why),
        })
        .map_err(|why| Fail::Error(format!("You have signed in, but that could not be saved in {}: {why}", path.display())))?;
    persist::keep_file(&path);
    drop(keeper);
    drop(shield);
    console.log(&format!("\nLogged in as {}", fresh.username().unwrap_or("(unknown)".into())));
    Ok(())
}

/// The cache file now. The TypeScript may be writing it: what is damaged is
/// looked at for a second.
fn held(client: &str) -> Held {
    let mut held = Cache::held(client);
    for _ in 0..40 {
        if matches!(held, Held::Cache(_) | Held::Gone) {
            break;
        }
        std::thread::sleep(Duration::from_millis(25));
        held = Cache::held(client);
    }
    held
}

/// Puts an answer with tokens into the cache file, and gives the access
/// token. `before` is the file as it was before the request; `refreshed` the
/// account whose refresh token was traded in, or `None` after a sign-in.
#[allow(clippy::too_many_arguments)]
fn keep(keeper: &mut Keeper, path: &std::path::Path, client: &str, before: Cache, answer: &Object, asked_at: u64, refreshed: Option<&str>, errors: Errors) -> Res<Token> {
    let mut once = false;
    let mut stored = false;
    let saved = keeper.settle(|| {
        // As MSAL does, the file is read again: the TypeScript may have
        // written it in the meantime.
        let latest = match held(client) {
            Held::Cache(cache) => Some(cache),
            // Every account was signed out. That holds for the one that asked,
            // but not for somebody who has signed in since.
            Held::Gone if refreshed.is_some() => None,
            Held::Gone => Some(Cache::empty(client)),
            // What is damaged is replaced by what was there before; anything
            // else is somebody's, and stays.
            Held::Damaged => Some(before.clone()),
            Held::Closed(why) => return Err(why),
        };
        let Some(mut cache) = latest else { return Ok(None) };
        // (An account that was signed out in the meantime stays so. MSAL
        // writes the file all the same.)
        stored = cache.store(answer, asked_at, refreshed).is_ok();
        // (A file `read` does not take says nothing about that.)
        once = cache.again().is_ok_and(|cache| !matches!(cache.access_token(), Ok(Found::Good(token)) if Some(token.secret.as_str()) == answer.get("access_token").and_then(Json::as_str)));
        Ok(Some(cache.to_text()))
    });
    if saved == Ok(true) {
        persist::keep_file(path);
        if stored {
            UNSAVED.store(false, Ordering::SeqCst);
        }
    }
    if let Err(why) = saved {
        not_saved(path, &why, errors);
    }
    usable(answer, asked_at, once)
}

fn not_saved(path: &std::path::Path, why: &str, errors: Errors) {
    say(errors, &format!("The sign-in was renewed, but could not be saved in {}: {why}\nIf the next command asks you to sign in, that is why.", path.display()));
}

/// The access token in an answer. Without one the command ends: the
/// JavaScript would only spend the new refresh token as well.
fn usable(answer: &Object, asked_at: u64, once: bool) -> Res<Token> {
    let secret = answer.get("access_token").and_then(Json::as_str).unwrap_or("");
    if !auth::sendable(secret) {
        return Err(Fail::Error("The sign-in service gave no access token that can be used. Run the command again.".into()));
    }
    let mut token = Token::new(secret.to_string(), auth::expiry(answer, asked_at));
    token.once = once;
    Ok(token)
}

/// `console.error(text)`, at once.
fn say(errors: Errors, text: &str) {
    write_error(&console::error_text(errors, text));
}

fn write_error(text: &str) {
    use std::io::Write;
    let mut stream = std::io::stderr().lock();
    let _ = stream.write_all(text.as_bytes()).and_then(|()| stream.flush());
}

/// What the service said to a request for tokens.
enum Reply {
    Tokens(Object),
    /// No tokens: what MSAL calls that in the next request, and the message
    /// of the error it makes of it.
    Refused { name: String, message: String },
    /// No answer.
    Lost,
}

/// An answer: always an object, as in MSAL, which makes one of a body that
/// is not JSON.
struct Answer {
    status: u16,
    body: Object,
}

/// A refresh that was refused.
struct Refusal {
    id: String,
    error: String,
}

struct Service {
    base: String,
    client: String,
}

/// `x-client-OS` and `x-client-CPU`: node's `process.platform` and
/// `process.arch`.
fn machine() -> (&'static str, &'static str) {
    let os = match std::env::consts::OS {
        "macos" => "darwin",
        "windows" => "win32",
        other => other,
    };
    let cpu = match std::env::consts::ARCH {
        "x86_64" => "x64",
        "aarch64" => "arm64",
        other => other,
    };
    (os, cpu)
}

/// A random GUID, which names a request in the service's logs.
fn guid() -> Result<String, HandBack> {
    let mut bytes = [0u8; 16];
    getrandom::getrandom(&mut bytes).map_err(|_| HandBack)?;
    bytes[6] = bytes[6] & 0x0f | 0x40;
    bytes[8] = bytes[8] & 0x3f | 0x80;
    let hex: String = bytes.iter().map(|byte| format!("{byte:02x}")).collect();
    Ok(format!("{}-{}-{}-{}-{}", &hex[..8], &hex[8..12], &hex[12..16], &hex[16..20], &hex[20..]))
}

/// `x-client-last-telemetry`: the request that failed before, if one did.
/// MSAL leaves out what would make the field longer than 330 characters.
fn last_telemetry(refusal: Option<&Refusal>) -> String {
    match refusal {
        None => "5|0|||0,0".to_string(),
        Some(Refusal { id, error }) if SILENT.len() + id.len() + json::js_len(error) + 3 < 330 => format!("5|0|{SILENT},{id}|{error}|1,0"),
        Some(_) => "5|0|||1,1".to_string(),
    }
}

impl Service {
    fn scope(&self) -> String {
        encode_uri_component(&auth::SCOPES.iter().chain(&auth::OIDC_DEFAULT_SCOPES).copied().collect::<Vec<_>>().join(" "))
    }

    /// The fields that say who asks.
    fn library(&self, api: &str, why: u8, refusal: Option<&Refusal>) -> String {
        let (os, cpu) = machine();
        format!(
            "client_info=1&x-client-SKU=msal.js.node&x-client-VER={MSAL_NODE}&x-client-OS={os}&x-client-CPU={cpu}&x-ms-lib-capability=retry-after, h429&x-client-current-telemetry=5|{api},{why},,,|,&x-client-last-telemetry={}",
            last_telemetry(refusal)
        )
    }

    /// Trades the refresh token of the account `home` in.
    fn refresh(&self, id: &str, secret: &str, home: &str, why: u8, shield: &Shield) -> Reply {
        let body = format!(
            "client_id={}&scope={}&grant_type=refresh_token&{}&refresh_token={}",
            encode_uri_component(&self.client),
            self.scope(),
            self.library(SILENT, why, None),
            encode_uri_component(secret)
        );
        // `buildClientInfoFromHomeAccountId`
        let mut parts = home.split('.');
        let mailbox = format!("Oid:{}@{}", parts.next().unwrap_or(""), parts.next().unwrap_or(""));
        match self.post(&format!("{TOKEN}?client-request-id={id}"), &body, Some(&mailbox), Some(shield)) {
            None => Reply::Lost,
            Some(answer) => tokens(answer),
        }
    }

    /// `getAuthCodeUrl`: where the browser signs in. It is Microsoft's own
    /// address also in a test, where no browser goes there.
    fn authorize_address(&self, redirect: &str, id: &str, verifier: &str, state: &str) -> String {
        use sha2::Digest;
        let (os, cpu) = machine();
        format!(
            "{LOGIN}{AUTHORIZE}?client_id={}&scope={}&redirect_uri={}&client-request-id={id}&response_mode=query&response_type=code&x-client-SKU=msal.js.node&x-client-VER={MSAL_NODE}&x-client-OS={os}&x-client-CPU={cpu}&client_info=1&code_challenge={}&code_challenge_method=S256&state={state}",
            encode_uri_component(&self.client),
            self.scope(),
            encode_uri_component(redirect),
            auth::to_base64url(&sha2::Sha256::digest(verifier)),
        )
    }

    /// `acquireTokenByCode`
    fn trade(&self, code: &str, redirect: &str, id: &str, verifier: &str, shield: &Shield) -> Option<Answer> {
        let (os, cpu) = machine();
        let body = format!(
            "client_id={}&redirect_uri={}&scope={}&code={}&x-client-SKU=msal.js.node&x-client-VER={MSAL_NODE}&x-client-OS={os}&x-client-CPU={cpu}&x-ms-lib-capability=retry-after, h429&x-client-current-telemetry=5|{BY_CODE},0,,,|,&x-client-last-telemetry={}&code_verifier={verifier}&grant_type=authorization_code&client_info=1",
            encode_uri_component(&self.client),
            encode_uri_component(redirect),
            self.scope(),
            encode_uri_component(code),
            last_telemetry(None),
        );
        self.post(&format!("{TOKEN}?client-request-id={id}"), &body, None, Some(shield))
    }

    /// `deviceCodeFlow(pca)`, after a refresh that was refused.
    fn device_code(&self, path: &std::path::Path, before: Cache, refusal: &Refusal, errors: Errors) -> Res<Token> {
        let network = || Fail::Error("network_error: Network request failed".into());
        let start = self.post(DEVICE_CODE, &format!("scope={}&client_id={}", self.scope(), encode_uri_component(&self.client)), None, None).ok_or_else(network)?;
        // The callback prints what the service wants the user to read.
        if let Some(first) = take_first() {
            say(errors, &first);
        }
        let text = |name: &str| start.body.get(name).map_or("undefined".to_string(), Json::to_text);
        match (start.body.get("message"), errors) {
            // bun prints a value that is no text in a colour of its own.
            (None, Errors::Red) => write_error("\x1b[0m\x1b[2mundefined\x1b[0m\n"),
            _ => say(errors, &text("message")),
        }
        let copied = start.body.get("user_code").and_then(Json::as_str).map(|code| copy(code.to_string(), errors));
        let done = self.poll(&start, &text("device_code"), path, before, refusal, errors);
        // The TypeScript waits for it as well, except when it ends with an
        // error.
        if let (Some(copied), Ok(_)) = (copied, &done) {
            let _ = copied.join();
        }
        done
    }

    /// `acquireTokenWithDeviceCode`: asks until the user has signed in.
    fn poll(&self, start: &Answer, code: &str, path: &std::path::Path, before: Cache, refusal: &Refusal, errors: Errors) -> Res<Token> {
        let number = |name: &str| match start.body.get(name) {
            Some(Json::Num(n)) => Some(*n),
            _ => None,
        };
        let ends = number("expires_in").map(|seconds| auth::now() as f64 + seconds);
        // (Without an interval MSAL would ask without a pause.)
        let interval = Duration::from_secs_f64(number("interval").unwrap_or(5.0).clamp(0.0, 3600.0));
        let id = guid().map_err(|_| Fail::Error(STOPPED.into()))?;
        let body = format!(
            "scope={}&client_id={}&grant_type=device_code&device_code={}&client-request-id={id}&{}",
            self.scope(),
            encode_uri_component(&self.client),
            encode_uri_component(code),
            self.library(DEVICE, 0, Some(refusal))
        );
        let asked_at = auth::now();
        let mut throttled = throttle(start);
        loop {
            if ends.is_some_and(|ends| auth::now() as f64 > ends) {
                return Err(Fail::Error("device_code_expired: Device code is expired.".into()));
            }
            if let Some(Throttle { until, message }) = throttled.take() {
                if std::time::SystemTime::now() <= until {
                    return Err(Fail::Error(message));
                }
            }
            let shield = Shield::new();
            let Some(answer) = self.post(&format!("{TOKEN}?client-request-id={id}"), &body, None, Some(&shield)) else {
                return Err(Fail::Error("network_error: Network request failed".into()));
            };
            throttled = throttle(&answer);
            // Only `error` counts here, whatever it is.
            match answer.body.get("error").filter(|error| error.truthy()) {
                Some(Json::Str(error)) if error == "authorization_pending" => {
                    drop(shield);
                    std::thread::sleep(interval);
                }
                Some(error) => {
                    return Err(Fail::Error(format!(
                        "post_request_failed: Post request failed from the network, could be a 4xx/5xx or a network unavailability. Please check the exact error code for details. {}",
                        error.to_text()
                    )))
                }
                None => {
                    let tokens = match tokens(answer) {
                        Reply::Tokens(tokens) => tokens,
                        Reply::Refused { message, .. } => return Err(Fail::Error(message)),
                        Reply::Lost => return Err(Fail::Error("network_error: Network request failed".into())),
                    };
                    // The lock and the room, now that they are needed. The
                    // user has signed in: without them the command goes on
                    // all the same.
                    if let Some(dir) = path.parent() {
                        let _ = std::fs::create_dir_all(dir);
                    }
                    let opened = Keeper::open(path, persist::LOCK_TIMEOUT, Some(errors)).map_err(Fail::from).and_then(|mut keeper| keeper.prepare().map(|()| keeper));
                    return match opened {
                        Ok(mut keeper) => keep(&mut keeper, path, &self.client, before, &tokens, asked_at, None, errors),
                        Err(_) => {
                            not_saved(path, "it cannot be written", errors);
                            usable(&tokens, asked_at, false)
                        }
                    };
                }
            }
        }
    }

    /// `sendPostRequestAsync`: `None` without an answer.
    #[cfg(feature = "net")]
    fn post(&self, path: &str, body: &str, mailbox: Option<&str>, shield: Option<&Shield>) -> Option<Answer> {
        let agent = ureq::Agent::config_builder()
            .http_status_as_error(false)
            .max_redirects(0)
            .max_redirects_will_error(false)
            .https_only(self.base == LOGIN)
            .proxy(None)
            .user_agent(concat!("onenote-cli/", env!("CARGO_PKG_VERSION")))
            .timeout_global(Some(persist::ANSWER_TIMEOUT))
            .build()
            .new_agent();
        let mut request = agent.post(format!("{}{path}", self.base)).header("Content-Type", "application/x-www-form-urlencoded;charset=utf-8");
        if let Some(mailbox) = mailbox {
            request = request.header("X-AnchorMailbox", mailbox);
        }
        let mut response = request.send(body).ok()?;
        if let Some(shield) = shield {
            shield.hold();
        }
        let status = response.status().as_u16();
        let bytes = response.body_mut().with_config().limit(16 * 1024 * 1024).read_to_vec().ok()?;
        let body = match json::parse_any(&String::from_utf8_lossy(&bytes)) {
            Ok(Json::Obj(body)) => body,
            // `parseBody` makes an error of it. (Its text also has the
            // answer's headers, which are left out here.)
            _ => {
                let (error, whose) = match status {
                    400..=499 => ("client_error", "A client"),
                    500..=599 => ("server_error", "A server"),
                    _ => ("unknown_error", "An unknown"),
                };
                let mut body = Object::new();
                body.set("error", json::string(error));
                body.set("error_description", json::string(&format!("{whose} error occured.\nHttp status code: {status}\nHttp status message: {}", response.status().canonical_reason().unwrap_or("Unknown"))));
                body
            }
        };
        Some(Answer { status, body })
    }

    #[cfg(not(feature = "net"))]
    fn post(&self, _path: &str, _body: &str, _mailbox: Option<&str>, _shield: Option<&Shield>) -> Option<Answer> {
        None
    }
}

/// `validateTokenResponse`
fn tokens(answer: Answer) -> Reply {
    let set = |name: &str| answer.body.get(name).filter(|value| value.truthy());
    if set("error").is_none() && set("error_description").is_none() && set("suberror").is_none() {
        return Reply::Tokens(answer.body);
    }
    let or_not = |name: &str| set(name).map_or("Not Available".to_string(), Json::to_text);
    let message = format!(
        "{}: Error(s): {} - Timestamp: {} - Description: {} - Correlation ID: {} - Trace ID: {}",
        answer.body.get("error").map_or("undefined".to_string(), Json::to_text),
        or_not("error_codes"),
        or_not("timestamp"),
        or_not("error_description"),
        or_not("correlation_id"),
        or_not("trace_id")
    );
    // `cacheFailedRequest`: the shortest name there is for it.
    let name = set("suberror").or(set("error")).map_or(format!("ServerError: {message}"), Json::to_text);
    Reply::Refused { name, message }
}

struct Throttle {
    until: std::time::SystemTime,
    message: String,
}

/// `ThrottlingUtils.postProcess`: after 429 or 5xx MSAL sends the same
/// request no more for a minute. (It means to go by the answer's
/// `Retry-After`, but looks for it under a spelling node does not use.)
fn throttle(answer: &Answer) -> Option<Throttle> {
    if answer.status != 429 && !(500..600).contains(&answer.status) {
        return None;
    }
    let codes = match answer.body.get("error_codes") {
        Some(Json::Arr(codes)) => codes.iter().map(Json::to_text).collect::<Vec<_>>().join(" "),
        _ => String::new(),
    };
    let message = match answer.body.get("error_description").filter(|text| text.truthy()) {
        Some(text) => format!("{codes}: {}", text.to_text()),
        None => codes,
    };
    Some(Throttle { until: std::time::SystemTime::now() + Duration::from_secs(60), message })
}

/// Copies the code the user has to type in to the clipboard, beside
/// everything else, and says so when it worked, as the TypeScript does. It
/// is done by the library the TypeScript does it with (clipboardy, in the
/// package), which knows every system's ways; without it, or without bun,
/// the code is only shown.
fn copy(code: String, errors: Errors) -> std::thread::JoinHandle<()> {
    std::thread::spawn(move || {
        use std::io::Write;
        use std::process::{Command, Stdio};
        let Some(root) = crate::js_fallback::package_root() else { return };
        let script = "const { default: clipboard } = await import('clipboardy'); await clipboard.write(await Bun.stdin.text());";
        let child = Command::new("bun").args(["-e", script]).current_dir(root).stdin(Stdio::piped()).stdout(Stdio::null()).stderr(Stdio::null()).spawn();
        let Ok(mut child) = child else { return };
        if let Some(mut stdin) = child.stdin.take() {
            let _ = stdin.write_all(code.as_bytes());
        }
        let started = std::time::Instant::now();
        loop {
            match child.try_wait() {
                Ok(Some(status)) if status.success() => return say(errors, &format!("(Code \"{code}\" copied to clipboard)")),
                Ok(None) if started.elapsed() < COPYING => std::thread::sleep(Duration::from_millis(10)),
                Ok(Some(_)) => return,
                _ => {
                    let _ = child.kill();
                    let _ = child.wait();
                    return;
                }
            }
        }
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_guid_is_random_and_of_version_four() {
        let (one, two) = (guid().unwrap(), guid().unwrap());
        assert_ne!(one, two);
        for id in [one, two] {
            let parts: Vec<usize> = id.split('-').map(str::len).collect();
            assert_eq!(parts, [8, 4, 4, 4, 12]);
            assert_eq!(&id[14..15], "4");
            assert!(matches!(&id[19..20], "8" | "9" | "a" | "b"));
        }
    }

    #[test]
    fn tokens_go_to_microsoft_or_to_this_machine() {
        assert!(LOGIN.starts_with("https://"));
        for other in ["https://example.com", "http://localhost:1", "http://127.0.0.1:1@example.com", "http://127.0.0.1.example.com:1", "http://127.0.0.1:1/?x", "http://127.0.0.2:1", "https://127.0.0.1:1", "http://127.0.0.1:1\n", ""] {
            assert!(!crate::graph::taken(other), "{other}");
        }
    }
}
