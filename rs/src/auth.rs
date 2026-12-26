//! Who is signed in, and the token for Microsoft Graph (src/auth.ts).
//!
//! The TypeScript asks MSAL (@azure/msal-node 2.16, msal-common 14.16) for
//! both, from ~/.onenote-cli/msal-cache.json. Here the cache is read as MSAL
//! reads it, for the shape MSAL itself writes after `onenote auth login`:
//! every key is the one MSAL makes for its entry, every account carries its
//! tenant profiles, every credential type is in its own section. Anything
//! else is `HandBack`, among it:
//!
//! - no account, or no refresh token for it (MSAL starts the device-code
//!   sign-in);
//! - two access tokens that fit (MSAL drops both);
//! - an access token that is good but due to be refreshed (`refresh_on`; MSAL
//!   uses it and refreshes behind the program's back);
//! - an account in the format before tenant profiles (MSAL rewrites it);
//! - two ID tokens for one tenant profile (MSAL deletes both);
//! - a refresh token of a family of client ids (Microsoft's own programs);
//! - an authority other than https://login.microsoftonline.com/common.
//!
//! An access token that has expired is refreshed by login.rs. What the
//! sign-in service answers goes into the cache through `Cache::store`, which
//! makes the file MSAL would write: the entries MSAL changes are changed, and
//! everything else in the file, known here or not, stays as and where it is.
//!
//! The tokens are never printed, logged or put into an error. The access
//! token goes only into the Authorization header of a request to the Graph
//! address (graph.rs), as in the TypeScript, the refresh token only into the
//! body of a request to the sign-in service (login.rs), and both into the
//! cache file they came from (persist.rs).

use std::path::PathBuf;

use crate::json::{self, Json, Object};
use crate::HandBack;

/// `DEFAULT_CONFIG.authority`: the one authority this reads tokens for.
const AUTHORITY: &str = "https://login.microsoftonline.com/common";

/// The other names of login.microsoftonline.com, as MSAL's built-in cloud
/// metadata lists them: an account or token of any of these environments
/// belongs to that authority.
const ALIASES: [&str; 4] = ["login.microsoftonline.com", "login.windows.net", "login.microsoft.com", "sts.windows.net"];

/// `SCOPES` in src/auth.ts: what every token is asked for.
pub const SCOPES: [&str; 9] = ["Notes.Read", "Notes.ReadWrite", "Notes.Read.All", "Notes.ReadWrite.All", "Files.Read", "Files.Read.All", "Files.ReadWrite", "Files.ReadWrite.All", "Sites.Read.All"];

/// The one of them MSAL writes new entries under (`getPreferredCache()`).
const PREFERRED: &str = "login.windows.net";

/// What MSAL adds to every request's scopes (`OIDC_DEFAULT_SCOPES`), and the
/// scopes it does not count when it compares two tokens (`OIDC_SCOPES`).
pub const OIDC_DEFAULT_SCOPES: [&str; 3] = ["openid", "profile", "offline_access"];
const OIDC_SCOPES: [&str; 4] = ["openid", "profile", "offline_access", "email"];

/// MSAL refreshes a token this many seconds before it expires
/// (`tokenRenewalOffsetSeconds`).
const RENEWAL: u64 = 300;

/// The client id, when the configuration is one the TypeScript signs in with.
pub enum Config {
    Client(String),
    /// `clientId` is still the placeholder: the TypeScript prints a notice
    /// and exits 1.
    Placeholder,
}

/// `os.homedir()`: HOME on Linux and macOS, USERPROFILE on Windows.
pub fn home() -> Result<PathBuf, HandBack> {
    let name = if cfg!(windows) { "USERPROFILE" } else { "HOME" };
    std::env::var_os(name).filter(|home| !home.is_empty()).map(PathBuf::from).ok_or(HandBack)
}

/// `inTestHome()` in src/test-home.ts: whether the home directory is a parity
/// run's. Only there do ONENOTE_GRAPH_BASE and ONENOTE_LOGIN_BASE count: a
/// variable can come from a `.env` file in a directory somebody else has
/// filled (the JavaScript's runtime loads it), and a token must not go where
/// that says.
pub fn in_test_home() -> Result<bool, HandBack> {
    Ok(test_home(&home()?.to_string_lossy()))
}

/// `/(^|[\\/])rustify-parity-/.test(home)`
fn test_home(home: &str) -> bool {
    home.split(['/', '\\']).any(|part| part.starts_with("rustify-parity-"))
}

fn env(name: &str) -> Result<Option<String>, HandBack> {
    match std::env::var(name) {
        Ok(value) => Ok(Some(value)),
        Err(std::env::VarError::NotPresent) => Ok(None),
        Err(std::env::VarError::NotUnicode(_)) => Err(HandBack),
    }
}

/// `loadConfig()`, then createPca's check of the client id.
pub fn config() -> Result<Config, HandBack> {
    if let Some(client) = env("ONENOTE_CLIENT_ID")?.filter(|id| !id.is_empty() && id != "YOUR_CLIENT_ID") {
        // `envAuthority || DEFAULT_CONFIG.authority`
        return match env("ONENOTE_AUTHORITY")?.filter(|authority| !authority.is_empty()) {
            None => Ok(Config::Client(client)),
            Some(authority) if authority == AUTHORITY => Ok(Config::Client(client)),
            Some(_) => Err(HandBack),
        };
    }
    // Without the file, or with one that is not JSON, the TypeScript writes
    // the default one first.
    let text = read_text(&home()?.join(".onenote-cli").join("config.json"))?.ok_or(HandBack)?;
    let Ok(Json::Obj(config)) = json::parse(&text) else { return Err(HandBack) };
    match (config.get("clientId"), config.get("authority")) {
        (Some(Json::Str(id)), _) if id == "YOUR_CLIENT_ID" => Ok(Config::Placeholder),
        (Some(Json::Str(id)), Some(Json::Str(authority))) if !id.is_empty() && authority == AUTHORITY => Ok(Config::Client(id.clone())),
        _ => Err(HandBack),
    }
}

/// The notice names the file as `path.join(homedir(), ".onenote-cli", "config.json")`
/// spells it. For a plain Windows drive path, turn both separators into
/// backslashes. Leave UNC and device paths, relative paths and components
/// that need normalization to the runtime.
fn windows_notice_path(home: &str) -> Result<String, HandBack> {
    if !matches!(home.as_bytes(), [b'A'..=b'Z' | b'a'..=b'z', b':', b'\\' | b'/', ..]) {
        return Err(HandBack);
    }
    let home = home.replace('/', "\\");
    let dir = home.strip_suffix('\\').unwrap_or(&home);
    if dir.split('\\').skip(1).any(|part| part.is_empty() || part.ends_with(['.', ' ']) || part.contains(':')) {
        return Err(HandBack);
    }
    Ok(format!(r"{dir}\.onenote-cli\config.json"))
}

/// The notice createPca prints for the placeholder client id, on stderr,
/// before `process.exit(1)`.
pub fn notice() -> Result<String, HandBack> {
    let home = home()?.into_os_string().into_string().map_err(|_| HandBack)?;
    let path = if cfg!(windows) {
        windows_notice_path(&home)?
    } else {
        let trimmed = if home.len() > 1 { home.strip_suffix('/').unwrap_or(&home) } else { &home };
        if trimmed.contains("//") || trimmed.split('/').any(|part| part == "." || part == "..") || trimmed.is_empty() {
            return Err(HandBack);
        }
        if trimmed == "/" { "/.onenote-cli/config.json".to_string() } else { format!("{trimmed}/.onenote-cli/config.json") }
    };
    Ok(format!(
        "Please configure your Azure AD app credentials in:\n  {path}\n\nTo register an app:\n  1. Go to https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps\n  2. New registration -> Name: onenote-cli, Supported account types: Personal + Org\n  3. Set platform to 'Mobile and desktop applications'\n  4. Copy the Application (client) ID into config.json\n\n"
    ))
}

/// A file as `readFile(path, "utf-8")` gives it: `None` when it does not
/// exist. Text that is not UTF-8 or starts with a byte order mark is
/// `HandBack` (the runtime has its own ways with both).
fn read_text(path: &std::path::Path) -> Result<Option<String>, HandBack> {
    match std::fs::read(path) {
        Ok(bytes) => {
            let text = String::from_utf8(bytes).map_err(|_| HandBack)?;
            if text.starts_with('\u{feff}') {
                return Err(HandBack);
            }
            Ok(Some(text))
        }
        Err(err) if err.kind() == std::io::ErrorKind::NotFound => Ok(None),
        Err(_) => Err(HandBack),
    }
}

/// An account as `getAllAccounts()` gives it: one for each tenant profile.
#[derive(Clone, Debug)]
pub struct Account {
    pub home_account_id: String,
    pub environment: String,
    pub tenant_id: String,
    pub username: String,
    /// `undefined` when neither the tenant profile nor the ID token has one.
    pub name: Option<String>,
}

/// `setCurrentAccount(account)`: the account (by `homeAccountId`) whose
/// tokens are asked for from now on. `None`: the first one.
static CURRENT: std::sync::Mutex<Option<String>> = std::sync::Mutex::new(None);

#[cfg_attr(not(any(target_os = "linux", target_os = "macos")), allow(dead_code))]
pub fn set_current(home_account_id: Option<&str>) {
    *CURRENT.lock().unwrap_or_else(|poisoned| poisoned.into_inner()) = home_account_id.map(str::to_string);
}

struct Entries<'a>(Vec<(String, &'a Object)>);

/// One section of the cache: an object of objects.
fn section<'a>(cache: &'a Object, name: &str) -> Result<Entries<'a>, HandBack> {
    match cache.get(name) {
        None | Some(Json::Null) => Ok(Entries(Vec::new())),
        Some(Json::Obj(entries)) => entries
            .entries()
            .map(|(key, value)| match value {
                Json::Obj(value) => Ok((key, value)),
                _ => Err(HandBack),
            })
            .collect::<Result<Vec<_>, _>>()
            .map(Entries),
        Some(_) => Err(HandBack),
    }
}

fn text<'a>(entry: &'a Object, key: &str) -> Result<&'a str, HandBack> {
    entry.get(key).and_then(Json::as_str).ok_or(HandBack)
}

fn optional_text<'a>(entry: &'a Object, key: &str) -> Result<Option<&'a str>, HandBack> {
    match entry.get(key) {
        None => Ok(None),
        Some(Json::Str(value)) => Ok(Some(value)),
        Some(_) => Err(HandBack),
    }
}

/// A time in seconds as MSAL stores it: digits only.
fn seconds(value: &str) -> Result<u64, HandBack> {
    if value.is_empty() || value.len() > 12 || !value.bytes().all(|b| b.is_ascii_digit()) {
        return Err(HandBack);
    }
    value.parse().map_err(|_| HandBack)
}

/// `TimeUtils.nowSeconds()`: rounded, not cut off. A clock before 1970 is 0.
pub fn now() -> u64 {
    std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map_or(0, |d| (d.as_millis() as u64 + 500) / 1000)
}

/// `~/.onenote-cli/msal-cache.json`
pub fn cache_path() -> Result<PathBuf, HandBack> {
    Ok(home()?.join(".onenote-cli").join("msal-cache.json"))
}

/// A key as `JSON.parse` keeps it, if no array index moves it to the front
/// of the object (and with it of MSAL's cache).
fn plain_key(key: &str) -> bool {
    !(!key.is_empty() && key.len() <= 10 && key.bytes().all(|b| b.is_ascii_digit()) && (key == "0" || !key.starts_with('0')))
}

/// An access token for Graph.
#[derive(Clone)]
pub struct Token {
    pub secret: String,
    expires_on: u64,
    /// MSAL would not find it in the cache, and ask for another one for the
    /// next request: the service gave it for fewer scopes than were asked for
    /// (as for a personal account), say.
    pub once: bool,
}

impl Token {
    pub fn new(secret: String, expires_on: u64) -> Token {
        Token { secret, expires_on, once: false }
    }

    /// Whether MSAL would refresh it now (`isTokenExpired`).
    pub fn stale(&self) -> bool {
        self.once || self.expired()
    }

    /// Whether it is old, or about to be.
    pub fn expired(&self) -> bool {
        now() + RENEWAL > self.expires_on
    }
}

/// What `acquireTokenSilent` finds in the cache.
pub enum Found {
    Good(Token),
    /// The refresh token has to be traded for a new access token. The number
    /// is what MSAL tells the sign-in service about why (`CacheOutcome`): 2,
    /// there is no access token that fits; 3, it has expired.
    Stale(u8),
}

/// What MSAL keeps in memory of the cache file, for the parts read here.
#[derive(Clone)]
pub struct Cache {
    client_id: String,
    accounts: Vec<Account>,
    access_tokens: Vec<AccessToken>,
    refresh_tokens: Vec<RefreshToken>,
    /// Whether the client id is one of a family that shares refresh tokens.
    family: bool,
    /// The file as it is.
    whole: Object,
}

#[derive(Clone)]
struct RefreshToken {
    home_account_id: String,
    environment: String,
    client_id: String,
    secret: String,
}

#[derive(Clone)]
struct AccessToken {
    home_account_id: String,
    environment: String,
    client_id: String,
    secret: String,
    realm: String,
    target: String,
    cached_at: u64,
    expires_on: u64,
    refresh_on: Option<u64>,
}

struct IdToken<'a> {
    home_account_id: &'a str,
    environment: &'a str,
    credential_type: &'a str,
    client_id: &'a str,
    realm: &'a str,
    secret: &'a str,
}

/// The claims an ID token's payload has, as far as tenant profiles use them.
struct Claims {
    tenant_id: String,
    name: Option<String>,
}

fn base64url(text: &str) -> Option<Vec<u8>> {
    let value = |b: u8| -> Option<u32> {
        Some(match b {
            b'A'..=b'Z' => b - b'A',
            b'a'..=b'z' => b - b'a' + 26,
            b'0'..=b'9' => b - b'0' + 52,
            b'-' => 62,
            b'_' => 63,
            _ => return None,
        } as u32)
    };
    if text.len() % 4 == 1 {
        return None;
    }
    let mut out = Vec::new();
    for chunk in text.as_bytes().chunks(4) {
        let mut acc = 0u32;
        for (i, b) in chunk.iter().enumerate() {
            acc |= value(*b)? << (18 - 6 * i);
        }
        let bytes = acc.to_be_bytes();
        out.extend_from_slice(&bytes[1..chunk.len()]);
    }
    Some(out)
}

/// Without padding.
pub fn to_base64url(bytes: &[u8]) -> String {
    const LETTERS: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";
    let mut out = String::new();
    for chunk in bytes.chunks(3) {
        let whole = chunk.iter().fold(0u32, |whole, byte| whole << 8 | u32::from(*byte)) << (8 * (3 - chunk.len()));
        for i in 0..=chunk.len() {
            out.push(LETTERS[(whole >> (18 - 6 * i) & 63) as usize] as char);
        }
    }
    out
}

/// `extractTokenClaims`: the JSON in the middle of `header.payload.signature`.
fn claims(secret: &str) -> Result<Claims, HandBack> {
    let parts: Vec<&str> = secret.split('.').collect();
    let [_, payload, _] = parts[..] else { return Err(HandBack) };
    if payload.is_empty() || !secret.is_ascii() || secret.bytes().any(|b| b.is_ascii_whitespace() || b == 0x0b) {
        return Err(HandBack);
    }
    let bytes = base64url(payload).ok_or(HandBack)?;
    let text = String::from_utf8(bytes).map_err(|_| HandBack)?;
    let Ok(Json::Obj(claims)) = json::parse(&text) else { return Err(HandBack) };
    // `tid || tfp || acr || ""`, each a string if it is there.
    let mut tenant_id = String::new();
    for key in ["tid", "tfp", "acr"] {
        match claims.get(key) {
            None | Some(Json::Null) => {}
            Some(Json::Str(value)) => {
                if tenant_id.is_empty() && !value.is_empty() {
                    tenant_id = value.clone();
                }
            }
            Some(_) => return Err(HandBack),
        }
    }
    for key in ["oid", "sub"] {
        if !matches!(claims.get(key), None | Some(Json::Null) | Some(Json::Str(_))) {
            return Err(HandBack);
        }
    }
    let name = match claims.get("name") {
        None => None,
        Some(Json::Str(name)) => Some(name.clone()),
        Some(_) => return Err(HandBack),
    };
    Ok(Claims { tenant_id, name })
}

/// MSAL's `matchEnvironment` with the built-in aliases.
fn same_cloud(a: &str, b: &str) -> bool {
    ALIASES.contains(&a) && ALIASES.contains(&b)
}

/// `toLowerCase()` of text that is ASCII; anything else hands back rather
/// than depend on which Unicode version lowercases it.
pub fn lower(text: &str) -> Result<String, HandBack> {
    if !text.is_ascii() {
        return Err(HandBack);
    }
    Ok(text.to_ascii_lowercase())
}

/// `generateCredentialKey` for an entry without claims hash or scheme.
fn credential_key(home: &str, environment: &str, credential_type: &str, client: &str, realm: &str, target: &str) -> Result<String, HandBack> {
    lower(&format!("{home}-{environment}-{credential_type}-{client}-{realm}-{target}--"))
}

/// The cache with what a killed command had written for it (`left`, the new
/// file beside it), or `None` when nothing in there is worth keeping.
///
/// The cache may have been written since, so only the tokens of an account
/// that is still in it are taken over, and only if it has older ones: MSAL
/// notes when an access token came, and the refresh token came with it. An
/// account that is not in the cache was signed out, or never got there; it
/// does not come back. A cache that is damaged is replaced as a whole.
pub fn recovered(cache: &str, left: &str) -> Option<String> {
    let Ok(Json::Obj(left)) = json::parse_any(left) else { return None };
    let tokens = |of: &Object| -> Vec<(String, Object)> {
        match of.get("RefreshToken") {
            Some(Json::Obj(tokens)) => tokens.entries().filter_map(|(key, entry)| Some((key, entry.as_object()?.clone()))).collect(),
            _ => Vec::new(),
        }
    };
    let field = |entry: &Object, name: &str| entry.get(name).and_then(Json::as_str).unwrap_or("").to_string();
    let new = tokens(&left);
    if !new.iter().any(|(_, entry)| !field(entry, "secret").is_empty()) {
        return None;
    }
    let mut cache = match json::parse_any(cache) {
        Ok(Json::Obj(cache)) if !cache.is_empty() => cache,
        Err(json::ParseError::Unsupported) => return None,
        _ => return Some(Json::Obj(left).compact()),
    };
    let old = tokens(&cache);
    let mut changed = false;
    for (key, entry) in new {
        let whose = (field(&entry, "home_account_id"), field(&entry, "client_id"));
        let of_theirs = |entry: &Json| entry.as_object().is_some_and(|entry| (field(entry, "home_account_id"), field(entry, "client_id")) == whose);
        // When their latest access token came.
        let came = |cache: &Object| match cache.get("AccessToken") {
            Some(Json::Obj(tokens)) => tokens.entries().filter(|(_, entry)| of_theirs(entry)).filter_map(|(_, entry)| field(entry.as_object()?, "cached_at").parse::<u64>().ok()).max(),
            _ => None,
        };
        let secret = field(&entry, "secret");
        let known = old.iter().find(|(name, _)| *name == key).map(|(_, entry)| field(entry, "secret"));
        if secret.is_empty() || known.is_none_or(|known| known == secret) || came(&left) < came(&cache) {
            continue;
        }
        for section in ["AccessToken", "RefreshToken", "IdToken"] {
            let Some(Json::Obj(theirs)) = left.get(section) else { continue };
            let Some(Json::Obj(ours)) = cache.get_mut(section) else { continue };
            for name in ours.keys() {
                if ours.get(&name).is_some_and(of_theirs) && theirs.get(&name).is_none() {
                    ours.remove(&name);
                }
            }
            for (name, entry) in theirs.entries().filter(|(_, entry)| of_theirs(entry)) {
                ours.set(&name, entry.clone());
            }
        }
        changed = true;
    }
    changed.then(|| Json::Obj(cache).compact())
}

/// What is in the cache file at the moment an answer has to be put into it,
/// when there is no handing back any more.
pub enum Held {
    /// No file: every account was signed out.
    Gone,
    /// Nothing, or a part of a file.
    Damaged,
    /// Something that must not be written over; why.
    Closed(String),
    Cache(Cache),
}

impl Cache {
    pub fn empty(client_id: &str) -> Cache {
        Cache { client_id: client_id.to_string(), accounts: Vec::new(), access_tokens: Vec::new(), refresh_tokens: Vec::new(), family: false, whole: Object::new() }
    }

    /// The cache file for `store` and `to_text`, also when it is of a shape
    /// that `read` does not take: another program may have written it while
    /// this one waited, and what it wrote has to stay.
    pub fn held(client_id: &str) -> Held {
        let Ok(path) = cache_path() else { return Held::Closed("there is no home directory".into()) };
        let bytes = match std::fs::read(path) {
            Ok(bytes) => bytes,
            Err(error) if error.kind() == std::io::ErrorKind::NotFound => return Held::Gone,
            Err(error) => return Held::Closed(error.to_string()),
        };
        Cache::held_in(client_id, String::from_utf8_lossy(&bytes).trim_start_matches('\u{feff}'))
    }

    fn held_in(client_id: &str, content: &str) -> Held {
        if let Ok(cache) = Cache::from_text(client_id, content) {
            return if cache.is_empty() { Held::Damaged } else { Held::Cache(cache) };
        }
        match json::parse_any(content) {
            Ok(Json::Obj(whole)) => {
                let strange = |name: &&'static str| !matches!(whole.get(name), None | Some(Json::Null | Json::Obj(_)));
                if let Some(name) = ["Account", "AccessToken", "RefreshToken", "IdToken", "AppMetadata"].into_iter().find(strange) {
                    return Held::Closed(format!("the {name} in it is no object"));
                }
                Held::Cache(Cache { whole, ..Cache::empty(client_id) })
            }
            Err(json::ParseError::Unsupported) => Held::Closed("it cannot be read".into()),
            _ => Held::Damaged,
        }
    }

    /// The cache as MSAL reads it for this client id; an empty one when
    /// there is no file, or an empty one.
    pub fn read(client_id: &str) -> Result<Cache, HandBack> {
        let content = read_text(&cache_path()?)?.unwrap_or_default();
        Cache::from_text(client_id, &content)
    }

    fn from_text(client_id: &str, content: &str) -> Result<Cache, HandBack> {
        if content.is_empty() {
            return Ok(Cache::empty(client_id));
        }
        let Ok(Json::Obj(cache)) = json::parse(content) else { return Err(HandBack) };
        let accounts = section(&cache, "Account")?;
        let id_tokens = section(&cache, "IdToken")?;
        let access_tokens = section(&cache, "AccessToken")?;
        let refresh_tokens = section(&cache, "RefreshToken")?;
        let app_metadata = section(&cache, "AppMetadata")?;
        // MSAL flattens the sections into one object: a key that is an array
        // index, or one in two sections, would move or replace an entry.
        let mut seen = std::collections::HashSet::new();
        for (key, _) in accounts.0.iter().chain(&id_tokens.0).chain(&access_tokens.0).chain(&refresh_tokens.0).chain(&app_metadata.0) {
            if !plain_key(key) || !seen.insert(key.clone()) {
                return Err(HandBack);
            }
        }
        // MSAL sorts entries by their credential type, not by section.
        let mut refresh = Vec::new();
        for (key, entry) in &refresh_tokens.0 {
            let token = RefreshToken {
                home_account_id: text(entry, "home_account_id")?.to_string(),
                environment: text(entry, "environment")?.to_string(),
                client_id: text(entry, "client_id")?.to_string(),
                secret: text(entry, "secret")?.to_string(),
            };
            let owner = optional_text(entry, "family_id")?.filter(|family| !family.is_empty()).unwrap_or(&token.client_id);
            let (realm, target) = (optional_text(entry, "realm")?.unwrap_or(""), optional_text(entry, "target")?.unwrap_or(""));
            if text(entry, "credential_type")? != "RefreshToken" || *key != credential_key(&token.home_account_id, &token.environment, "RefreshToken", owner, realm, target)? {
                return Err(HandBack);
            }
            refresh.push(token);
        }
        let mut family = false;
        for (key, entry) in &app_metadata.0 {
            // MSAL drops an entry whose key does not begin so.
            if !key.starts_with("appmetadata-") {
                return Err(HandBack);
            }
            family |= text(entry, "client_id")? == client_id && optional_text(entry, "family_id")?.is_some_and(|family| !family.is_empty());
        }

        let mut ids = Vec::new();
        for (key, entry) in &id_tokens.0 {
            let token = IdToken {
                home_account_id: text(entry, "home_account_id")?,
                environment: text(entry, "environment")?,
                credential_type: text(entry, "credential_type")?,
                client_id: text(entry, "client_id")?,
                realm: text(entry, "realm")?,
                secret: text(entry, "secret")?,
            };
            if token.credential_type != "IdToken" || *key != credential_key(token.home_account_id, token.environment, "IdToken", token.client_id, token.realm, "")? {
                return Err(HandBack);
            }
            ids.push(token);
        }

        let mut tokens = Vec::new();
        for (key, entry) in &access_tokens.0 {
            if text(entry, "credential_type")? != "AccessToken" || entry.get("requestedClaimsHash").is_some_and(Json::truthy) {
                return Err(HandBack);
            }
            if !matches!(optional_text(entry, "token_type")?, None | Some("Bearer")) {
                return Err(HandBack);
            }
            let token = AccessToken {
                home_account_id: text(entry, "home_account_id")?.to_string(),
                environment: text(entry, "environment")?.to_string(),
                client_id: text(entry, "client_id")?.to_string(),
                secret: text(entry, "secret")?.to_string(),
                realm: text(entry, "realm")?.to_string(),
                target: text(entry, "target")?.to_string(),
                cached_at: seconds(text(entry, "cached_at")?)?,
                expires_on: seconds(text(entry, "expires_on")?)?,
                refresh_on: optional_text(entry, "refresh_on")?.map(seconds).transpose()?,
            };
            if *key != credential_key(&token.home_account_id, &token.environment, "AccessToken", &token.client_id, &token.realm, &token.target)? {
                return Err(HandBack);
            }
            tokens.push(token);
        }

        // getAllAccounts(): every account with tenant profiles, one entry for
        // each profile, with what the profile and the ID token say.
        let mut list = Vec::new();
        for (key, entry) in &accounts.0 {
            let home_account_id = text(entry, "home_account_id")?;
            let environment = text(entry, "environment")?;
            let realm = text(entry, "realm")?;
            text(entry, "local_account_id")?;
            text(entry, "authority_type")?;
            let username = text(entry, "username")?;
            let name = optional_text(entry, "name")?;
            let home_tenant = home_account_id.split('.').nth(1).filter(|tenant| !tenant.is_empty()).unwrap_or(realm);
            if home_account_id.is_empty() || !ALIASES.contains(&environment) || *key != lower(&format!("{home_account_id}-{environment}-{home_tenant}"))? {
                return Err(HandBack);
            }
            // Without tenant profiles MSAL migrates the account and rewrites
            // the file.
            let Some(Json::Arr(profiles)) = entry.get("tenantProfiles") else { return Err(HandBack) };
            let mut seen_tenants = std::collections::HashSet::new();
            for profile in profiles {
                let Json::Str(profile) = profile else { return Err(HandBack) };
                let Ok(Json::Obj(profile)) = json::parse(profile) else { return Err(HandBack) };
                if profile.keys().iter().any(|key| !matches!(key.as_str(), "tenantId" | "localAccountId" | "name" | "isHomeTenant")) {
                    return Err(HandBack);
                }
                let tenant_id = text(&profile, "tenantId")?;
                text(&profile, "localAccountId")?;
                if tenant_id.is_empty() || !seen_tenants.insert(tenant_id.to_string()) || !matches!(profile.get("isHomeTenant"), Some(Json::Bool(_))) {
                    return Err(HandBack);
                }
                let mut account = Account {
                    home_account_id: home_account_id.to_string(),
                    environment: environment.to_string(),
                    tenant_id: tenant_id.to_string(),
                    username: username.to_string(),
                    name: name.map(str::to_string),
                };
                if profile.get("name").is_some() {
                    account.name = optional_text(&profile, "name")?.map(str::to_string);
                }
                let tenant = lower(tenant_id)?;
                let matching: Vec<&IdToken> = ids
                    .iter()
                    .filter(|token| {
                        token.client_id == client_id
                            && token.home_account_id == home_account_id
                            && same_cloud(environment, token.environment)
                            && token.realm.to_ascii_lowercase() == tenant
                    })
                    .collect();
                match matching[..] {
                    [] => {}
                    [token] => {
                        let claims = claims(token.secret)?;
                        account.tenant_id = claims.tenant_id;
                        account.name = claims.name;
                    }
                    _ => return Err(HandBack),
                }
                list.push(account);
            }
        }
        Ok(Cache { client_id: client_id.to_string(), accounts: list, access_tokens: tokens, refresh_tokens: refresh, family, whole: cache })
    }

    /// The cache as the next request finds it.
    pub fn again(&self) -> Result<Cache, HandBack> {
        Cache::from_text(&self.client_id, &self.to_text())
    }

    /// Whether there is nothing at all in the file.
    pub fn is_empty(&self) -> bool {
        self.whole.is_empty()
    }

    pub fn accounts(&self) -> &[Account] {
        &self.accounts
    }

    /// The account whose token is wanted: the current one (`set_current`),
    /// otherwise the first.
    fn current(&self) -> Option<&Account> {
        match CURRENT.lock().unwrap_or_else(|poisoned| poisoned.into_inner()).as_deref() {
            Some(home) => self.accounts.iter().find(|account| account.home_account_id == home),
            None => self.accounts.first(),
        }
    }

    /// What `acquireTokenSilent` finds for the current account.
    pub fn access_token(&self) -> Result<Found, HandBack> {
        self.access_token_of(self.current().ok_or(HandBack)?)
    }

    pub fn access_token_of(&self, account: &Account) -> Result<Found, HandBack> {
        let realm = if account.tenant_id.is_empty() { "common".to_string() } else { lower(&account.tenant_id)? };
        let wanted: Vec<String> = SCOPES.iter().map(|scope| scope.to_ascii_lowercase()).collect();
        let matching: Vec<&AccessToken> = self
            .access_tokens
            .iter()
            .filter(|token| {
                let has: std::collections::HashSet<String> = token.target.split(' ').map(str::trim).filter(|scope| !scope.is_empty()).map(str::to_ascii_lowercase).collect();
                token.client_id == self.client_id
                    && token.home_account_id == account.home_account_id
                    && same_cloud(&account.environment, &token.environment)
                    && token.realm.to_ascii_lowercase() == realm
                    && wanted.iter().all(|scope| has.contains(scope))
            })
            .collect();
        let token = match matching[..] {
            [] => return Ok(Found::Stale(2)),
            [token] => token,
            _ => return Err(HandBack),
        };
        let now = now();
        let found = Token::new(token.secret.clone(), token.expires_on);
        // A time of caching in the future: the clock was turned back.
        if token.cached_at > now || found.stale() {
            return Ok(Found::Stale(3));
        }
        if token.refresh_on.is_some_and(|at| at <= now) || !sendable(&token.secret) {
            return Err(HandBack);
        }
        Ok(Found::Good(found))
    }

    /// The refresh token MSAL takes for the current account, and the
    /// account's `homeAccountId`.
    pub fn refresh_token(&self) -> Result<(&str, &str), HandBack> {
        self.refresh_token_of(self.current().ok_or(HandBack)?)
    }

    pub fn refresh_token_of<'a>(&'a self, account: &'a Account) -> Result<(&'a str, &'a str), HandBack> {
        if self.family {
            return Err(HandBack);
        }
        self.refresh_tokens
            .iter()
            .find(|token| token.client_id == self.client_id && token.home_account_id == account.home_account_id && same_cloud(&account.environment, &token.environment))
            .filter(|token| !token.secret.is_empty())
            .map(|token| (token.secret.as_str(), account.home_account_id.as_str()))
            .ok_or(HandBack)
    }

    /// The file as MSAL writes it back (`TokenCache.serialize`).
    pub fn to_text(&self) -> String {
        let mut whole = self.whole.clone();
        // MSAL adds the sections that are not there, in this order.
        for name in ["Account", "AccessToken", "RefreshToken", "IdToken", "AppMetadata"] {
            if !matches!(whole.get(name), Some(Json::Obj(_))) {
                whole.set(name, Json::Obj(Object::new()));
            }
        }
        // It reads the tenant profiles, which are JSON in a string, and
        // writes them anew.
        for (_, account) in objects(&mut whole, "Account") {
            if let Some(Json::Arr(profiles)) = account.get_mut("tenantProfiles") {
                for profile in profiles {
                    if let Some(Ok(parsed)) = profile.as_str().map(json::parse) {
                        *profile = Json::Str(parsed.compact());
                    }
                }
            }
        }
        Json::Obj(whole).compact()
    }

    /// `login()` in src/auth.ts, which signs in with a cache of its own
    /// (`fresh`) and then puts what is in that into this one: an entry of the
    /// same key takes the place of the one here, whatever that had. MSAL has
    /// no part in it, so nothing else is written anew.
    pub fn with(&self, fresh: &Cache) -> String {
        let mut whole = self.whole.clone();
        for name in ["Account", "IdToken", "AccessToken", "RefreshToken", "AppMetadata"] {
            if !matches!(whole.get(name), Some(Json::Obj(_))) {
                whole.set(name, Json::Obj(Object::new()));
            }
            let (Some(Json::Obj(section)), Some(Json::Obj(new))) = (whole.get_mut(name), fresh.whole.get(name)) else { continue };
            for (key, entry) in new.entries() {
                section.set(&key, entry.clone());
            }
        }
        Json::Obj(whole).compact()
    }

    /// The `username` of the first account as it is written there, when
    /// there is one.
    pub fn username(&self) -> Option<String> {
        match self.whole.get("Account") {
            Some(Json::Obj(accounts)) => accounts.entries().next().map(|(_, account)| account.as_object().and_then(|account| account.get("username")).and_then(Json::as_str).unwrap_or("").to_string()),
            _ => None,
        }
    }

    /// `handleServerTokenResponse` and `saveCacheRecord`: puts the tokens of
    /// an answer of the sign-in service into the cache. `asked_at` is the
    /// time just before the request, `refreshed` the `homeAccountId` whose
    /// refresh token was traded in, if one was.
    ///
    /// `Err` when nothing was put in: MSAL does not store tokens for an
    /// account that is not in the cache any more (signed out in the
    /// meantime).
    pub fn store(&mut self, answer: &Object, asked_at: u64, refreshed: Option<&str>) -> Result<(), Unknown> {
        let field = |name: &str| answer.get(name).and_then(Json::as_str).filter(|value| !value.is_empty());
        let id_token = field("id_token").and_then(|secret| Some((secret, payload(secret)?)));
        let claim = |name: &str| id_token.as_ref().and_then(|(_, claims)| claims.get(name)).and_then(Json::as_str).filter(|value| !value.is_empty());
        let client_info = field("client_info").and_then(|info| match json::parse_any(&String::from_utf8(base64url(info.trim_end_matches('='))?).ok()?).ok()? {
            Json::Obj(info) => Some((info.get("uid")?.as_str()?.to_string(), info.get("utid")?.as_str()?.to_string())),
            _ => None,
        });
        // `generateHomeAccountId`. (An answer to a refresh that does not say
        // whose it is, which Microsoft does not send, is for the account that
        // asked: its new refresh token must not be lost.)
        let home = match &client_info {
            Some((uid, utid)) if !uid.is_empty() && !utid.is_empty() => format!("{uid}.{utid}"),
            _ => refreshed.or(claim("sub")).unwrap_or("").to_string(),
        };
        let tenant = ["tid", "tfp", "acr"].into_iter().find_map(claim);

        // `buildAccountToCache`: the account as it is, with the tenant added
        // if it is a new one.
        let known = objects(&mut self.whole, "Account").into_iter().find(|(key, _)| key.starts_with(&home.to_lowercase())).map(|(key, _)| key);
        if refreshed.is_some() && known.is_none() {
            return Err(Unknown);
        }
        if id_token.is_some() {
            let home_tenant = home.split('.').nth(1);
            let profile = |tenant: &str, local: &str| {
                let mut profile = Object::new();
                profile.set("tenantId", json::string(tenant));
                profile.set("localAccountId", json::string(local));
                if let Some(name) = id_token.as_ref().and_then(|(_, claims)| claims.get("name")) {
                    profile.set("name", name.clone());
                }
                profile.set("isHomeTenant", Json::Bool(!tenant.is_empty() && home_tenant == Some(tenant)));
                Json::Str(Json::Obj(profile).compact())
            };
            let local = claim("oid").or(claim("sub")).unwrap_or("");
            match &known {
                Some(key) => {
                    let Some(Json::Obj(account)) = self.section("Account").get_mut(key) else { return Err(Unknown) };
                    let tenant = tenant.or(account.get("realm").and_then(Json::as_str)).unwrap_or("").to_string();
                    if let Some(Json::Arr(profiles)) = account.get_mut("tenantProfiles") {
                        let is_there = profiles.iter().filter_map(|profile| json::parse(profile.as_str()?).ok()).any(|profile| matches!(profile.prop("tenantId"), Ok(Some(Json::Str(id))) if *id == tenant));
                        if !tenant.is_empty() && !is_there {
                            profiles.push(profile(&tenant, local));
                        }
                    }
                }
                None => {
                    // `AccountEntity.createAccount`
                    let (uid, utid) = client_info.clone().unwrap_or_default();
                    let or = |first: String, then: Option<&str>| if first.is_empty() { then.unwrap_or("").to_string() } else { first };
                    let realm = or(utid, tenant);
                    let email = id_token.as_ref().and_then(|(_, claims)| match claims.get("emails") {
                        Some(Json::Arr(emails)) => emails.first().and_then(Json::as_str),
                        _ => None,
                    });
                    let mut account = Object::new();
                    for (name, value) in [
                        ("home_account_id", home.clone()),
                        ("environment", PREFERRED.to_string()),
                        ("realm", realm.clone()),
                        ("local_account_id", or(uid, claim("oid").or(claim("sub")))),
                        ("username", claim("preferred_username").or(claim("upn")).or(email).unwrap_or("").to_string()),
                        ("authority_type", "MSSTS".to_string()),
                        ("name", claim("name").unwrap_or("").to_string()),
                    ] {
                        account.set(name, Json::Str(value));
                    }
                    if let Some(info) = field("client_info") {
                        account.set("client_info", json::string(info));
                    }
                    account.set("tenantProfiles", Json::Arr(vec![profile(tenant.unwrap_or(""), local)]));
                    let key = format!("{home}-{PREFERRED}-{}", home_tenant.filter(|tenant| !tenant.is_empty()).unwrap_or(&realm)).to_lowercase();
                    self.section("Account").set(&key, Json::Obj(account));
                }
            }
        }

        let client = self.client_id.clone();
        if let Some((secret, _)) = &id_token {
            self.put("IdToken", &home, "IdToken", &client, "", &[("secret", Some(secret.to_string())), ("realm", Some(tenant.unwrap_or("").to_string()))]);
        }

        if let Some(secret) = field("access_token") {
            let target = match field("scope") {
                Some(scopes) => scope_set(scopes.split(' ')),
                None => scope_set(SCOPES.into_iter().chain(OIDC_DEFAULT_SCOPES)),
            };
            let realm = tenant.unwrap_or("common");
            self.drop_replaced(&home, realm, &target);
            let expires_on = asked_at as f64 + seconds_in(answer, "expires_in");
            let refresh_in = seconds_in(answer, "refresh_in");
            let written = |seconds: f64| Some(json::number_to_string(seconds));
            self.put(
                "AccessToken",
                &home,
                "AccessToken",
                &client,
                "",
                &[
                    ("secret", Some(secret.to_string())),
                    ("realm", Some(realm.to_string())),
                    ("target", Some(target.join(" "))),
                    ("cached_at", Some(now().to_string())),
                    ("expires_on", written(expires_on)),
                    ("extended_expires_on", written(expires_on + seconds_in(answer, "ext_expires_in"))),
                    ("refresh_on", if refresh_in > 0.0 { written(asked_at as f64 + refresh_in) } else { None }),
                    ("key_id", None),
                    ("token_type", Some(field("token_type").unwrap_or("Bearer").to_string())),
                    ("requestedClaims", None),
                    ("requestedClaimsHash", None),
                    ("userAssertionHash", None),
                ],
            );
        }

        let family = field("foci");
        if let Some(secret) = field("refresh_token") {
            self.put("RefreshToken", &home, "RefreshToken", &client, family.unwrap_or(""), &[("secret", Some(secret.to_string())), ("family_id", family.map(str::to_string)), ("target", None), ("realm", None)]);
        }
        if let Some(family) = family {
            let mut metadata = Object::new();
            metadata.set("client_id", json::string(&client));
            metadata.set("environment", json::string(PREFERRED));
            metadata.set("family_id", json::string(family));
            let key = format!("appmetadata-{PREFERRED}-{client}").to_lowercase();
            merge(self.section("AppMetadata"), &key, metadata.entries().map(|(name, value)| (name, Some(value.clone()))).collect());
        }
        Ok(())
    }

    /// `removeAccount(account)` for the account of that name (its place in
    /// `accounts()`): the account and every token of its, for any client.
    pub fn remove(&mut self, at: usize) {
        let Some(account) = self.accounts.get(at) else { return };
        let id = format!("{}-{}", account.home_account_id, account.environment).to_lowercase();
        let tenant = account.home_account_id.split('.').nth(1).filter(|tenant| !tenant.is_empty()).unwrap_or(&account.tenant_id);
        let key = format!("{id}-{tenant}").to_lowercase();
        // MSAL looks the account up by that key and does nothing without it.
        if self.section("Account").get(&key).is_none() {
            return;
        }
        for section in ["IdToken", "AccessToken", "RefreshToken", "Account", "AppMetadata"] {
            let entries = self.section(section);
            for key in entries.keys() {
                if key.contains(&id) {
                    entries.remove(&key);
                }
            }
        }
    }

    /// A section of the file, which is made if it is not there.
    fn section(&mut self, name: &str) -> &mut Object {
        if !matches!(self.whole.get(name), Some(Json::Obj(_))) {
            // In MSAL's order (see `to_text`).
            for name in ["Account", "AccessToken", "RefreshToken", "IdToken", "AppMetadata"] {
                if !matches!(self.whole.get(name), Some(Json::Obj(_))) {
                    self.whole.set(name, Json::Obj(Object::new()));
                }
            }
        }
        match self.whole.get_mut(name) {
            Some(Json::Obj(section)) => section,
            _ => unreachable!("one of the five sections"),
        }
    }

    /// Writes one credential. An entry of the same key keeps its place and
    /// whatever else it has.
    fn put(&mut self, section: &str, home: &str, kind: &str, client: &str, family: &str, more: &[(&str, Option<String>)]) {
        let value = |name: &str| more.iter().find(|(field, _)| *field == name).and_then(|(_, value)| value.as_deref()).unwrap_or("");
        // Only an access token that is no bearer token is another kind, with
        // its scheme in the key.
        let scheme = Some(value("token_type").to_lowercase()).filter(|scheme| scheme != "bearer").unwrap_or_default();
        let kind = if scheme.is_empty() { kind } else { "AccessToken_With_AuthScheme" };
        let owner = if family.is_empty() { client } else { family };
        let key = format!("{home}-{PREFERRED}-{kind}-{owner}-{}-{}--{scheme}", value("realm"), value("target")).to_lowercase();
        let mut fields = vec![
            ("home_account_id".to_string(), Some(json::string(home))),
            ("environment".to_string(), Some(json::string(PREFERRED))),
            ("credential_type".to_string(), Some(json::string(kind))),
            ("client_id".to_string(), Some(json::string(client))),
        ];
        fields.extend(more.iter().map(|(name, value)| (name.to_string(), value.clone().map(Json::Str))));
        merge(self.section(section), &key, fields);
    }

    /// `saveAccessToken`: a new access token takes the place of those of the
    /// same account and client that share a scope with it.
    fn drop_replaced(&mut self, home: &str, realm: &str, target: &[String]) {
        let mut wanted: Vec<&str> = target.iter().map(String::as_str).collect();
        // `containsOnlyOIDCScopes`
        let lowered: Vec<String> = target.iter().map(|scope| scope.to_lowercase()).collect();
        if OIDC_SCOPES.iter().filter(|scope| lowered.iter().any(|has| has == *scope)).count() != wanted.len() {
            wanted.retain(|scope| !OIDC_SCOPES.contains(scope));
        }
        let client = self.client_id.clone();
        let entries = self.section("AccessToken");
        for (key, entry) in entries.entries().filter_map(|(key, entry)| Some((key, entry.as_object()?.clone()))).collect::<Vec<_>>() {
            let has = |name: &str| entry.get(name).and_then(Json::as_str).unwrap_or("");
            if has("client_id") != client || has("home_account_id") != home || !same_cloud(has("environment"), PREFERRED) || has("realm").to_lowercase() != realm.to_lowercase() || has("credential_type") != "AccessToken" {
                continue;
            }
            // `intersectingScopeSets`: the union is smaller than the two.
            let old = scope_set(has("target").split(' '));
            let union: std::collections::HashSet<String> = old.iter().map(|scope| scope.to_lowercase()).chain(wanted.iter().map(|scope| scope.to_lowercase())).collect();
            let new_key = format!("{home}-{PREFERRED}-accesstoken-{client}-{realm}-{}--", target.join(" ")).to_lowercase();
            // (The one of the same key is written over where it is.)
            if union.len() < old.len() + wanted.len() && key != new_key {
                entries.remove(&key);
            }
        }
    }
}

/// The account a refresh token was traded for is not in the cache.
#[derive(Debug, PartialEq)]
pub struct Unknown;

/// Whether a token can go into a header as it is.
pub fn sendable(secret: &str) -> bool {
    !secret.is_empty() && secret.bytes().all(|b| (0x21..0x7f).contains(&b))
}

/// The entries of a section, to change them.
fn objects<'a>(whole: &'a mut Object, section: &str) -> Vec<(String, &'a mut Object)> {
    match whole.get_mut(section) {
        Some(Json::Obj(section)) => section.entries_mut().filter_map(|(key, value)| if let Json::Obj(entry) = value { Some((key.to_string(), entry)) } else { None }).collect(),
        _ => Vec::new(),
    }
}

/// `mergeUpdates` for one entry: its fields are set where they are, new ones
/// added at the end, and those that are undefined taken out.
fn merge(section: &mut Object, key: &str, fields: Vec<(String, Option<Json>)>) {
    if !matches!(section.get(key), Some(Json::Obj(_))) {
        section.set(key, Json::Obj(Object::new()));
    }
    let Some(Json::Obj(entry)) = section.get_mut(key) else { return };
    for (name, value) in fields {
        match value {
            Some(value) => entry.set(&name, value),
            None => entry.remove(&name),
        }
    }
}

/// `new ScopeSet(…)`: trimmed, without empty ones, each once.
fn scope_set<'a>(scopes: impl Iterator<Item = &'a str>) -> Vec<String> {
    let mut set: Vec<String> = Vec::new();
    for scope in scopes.map(json::js_trim).filter(|scope| !scope.is_empty()) {
        if !set.iter().any(|has| has == scope) {
            set.push(scope.to_string());
        }
    }
    set
}

/// A number of seconds in an answer, which may be written as text; 0 for
/// anything else.
fn seconds_in(answer: &Object, name: &str) -> f64 {
    match answer.get(name) {
        Some(Json::Num(n)) => *n,
        Some(Json::Str(text)) => crate::graph::parse_int(text).unwrap_or(0.0),
        _ => 0.0,
    }
}

/// When the access token of an answer expires.
pub fn expiry(answer: &Object, asked_at: u64) -> u64 {
    (asked_at as f64 + seconds_in(answer, "expires_in")) as u64
}

/// Whether an answer has an ID token that MSAL cannot read.
pub fn unreadable_id_token(answer: &Object) -> bool {
    answer.get("id_token").filter(|token| token.truthy()).is_some_and(|token| token.as_str().and_then(payload).is_none())
}

/// `extractTokenClaims`, for an answer that has to be dealt with whatever is
/// in it: `None` where MSAL throws.
fn payload(secret: &str) -> Option<Object> {
    let parts: Vec<&str> = secret.split('.').collect();
    let [_, payload, _] = parts[..] else { return None };
    match json::parse_any(&String::from_utf8(base64url(payload.trim_end_matches('='))?).ok()?) {
        Ok(Json::Obj(claims)) => Some(claims),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn windows_notice_spells_the_path_as_bun_does() {
        // These node:path.win32.join examples check spelling on any host.
        // The graph and handback cases on Windows also exercise USERPROFILE,
        // reading the file and printing the notice through a pipe.
        for (home, expected) in [
            (r"C:\", r"C:\.onenote-cli\config.json"),
            ("d:/", r"d:\.onenote-cli\config.json"),
            (r"C:\Users\Alice", r"C:\Users\Alice\.onenote-cli\config.json"),
            ("x:/Users/Test User/", r"x:\Users\Test User\.onenote-cli\config.json"),
            (r"D:\Users/東西\", r"D:\Users\東西\.onenote-cli\config.json"),
        ] {
            assert_eq!(windows_notice_path(home).ok().as_deref(), Some(expected), "{home}");
        }
    }

    #[test]
    fn windows_notice_leaves_other_profiles_to_bun() {
        for home in [
            "", "C:", "C:Users", "1:/Users", r"\Users", r"\\server\share", r"\\?\C:\Users", r"\\.\C:\Users",
            r"C:\\Users", "C:/Users//", "C:/./Users", "C:/Users/../Other", "C:/Users./Alice", "C:/Users /Alice", "C:/D:/Users",
        ] {
            assert!(windows_notice_path(home).is_err(), "{home}");
        }
    }

    #[test]
    fn base64url_decodes_without_padding() {
        assert_eq!(base64url("eyJhIjoxfQ").as_deref(), Some(&b"{\"a\":1}"[..]));
        assert_eq!(base64url("YQ").as_deref(), Some(&b"a"[..]));
        assert_eq!(base64url("YWI").as_deref(), Some(&b"ab"[..]));
        assert_eq!(base64url("YWJj").as_deref(), Some(&b"abc"[..]));
        assert_eq!(base64url("Y"), None);
        for bytes in [&b""[..], b"a", b"ab", b"abc", b"\xff\xfe\xfb\x00"] {
            assert_eq!(base64url(&to_base64url(bytes)).as_deref(), Some(bytes));
        }
        assert_eq!(to_base64url(b"\xfb\xff"), "-_8");
        assert_eq!(base64url("YW+j"), None);
    }

    #[test]
    fn the_stand_in_counts_only_in_a_test() {
        for home in ["/tmp/rustify-parity-x1/home", "C:\\Temp\\rustify-parity-x1\\home", "rustify-parity-"] {
            assert!(test_home(home), "{home}");
        }
        for home in ["", "/", "/home/alice", "/home/not-rustify-parity-x", "C:\\Users\\alice"] {
            assert!(!test_home(home), "{home}");
        }
    }

    #[test]
    fn what_a_killed_command_left_is_taken_over_for_accounts_that_are_still_there() {
        // Each account: its name, its refresh token, when that came.
        let cache = |accounts: &[(&str, &str, u64)]| {
            let entries = |of: &dyn Fn(&(&str, &str, u64)) -> String| accounts.iter().map(of).collect::<Vec<_>>().join(",");
            format!(
                r#"{{"RefreshToken":{{{}}},"AccessToken":{{{}}}}}"#,
                entries(&|(who, secret, _)| format!(r#""{who}-rt":{{"home_account_id":"{who}","client_id":"c","secret":"{secret}"}}"#)),
                entries(&|(who, secret, at)| format!(r#""{who}-at-{at}":{{"home_account_id":"{who}","client_id":"c","secret":"at-{secret}","cached_at":"{at}"}}"#))
            )
        };
        let old = cache(&[("a", "a1", 10)]);
        // The cache was not written since, or somebody else has signed in.
        assert_eq!(recovered(&old, &cache(&[("a", "a2", 20)])), Some(cache(&[("a", "a2", 20)])));
        assert_eq!(recovered(&cache(&[("a", "a1", 10), ("b", "b1", 30)]), &cache(&[("a", "a2", 20)])).unwrap().matches("a1").count(), 0);
        assert!(recovered(&cache(&[("a", "a1", 10), ("b", "b1", 30)]), &cache(&[("a", "a2", 20)])).unwrap().contains(r#""b1""#));
        // The account has been refreshed since, or signed out.
        assert_eq!(recovered(&cache(&[("a", "a3", 30)]), &cache(&[("a", "a2", 20)])), None);
        assert_eq!(recovered(&cache(&[("b", "b1", 30)]), &cache(&[("a", "a2", 20), ("b", "b1", 30)])), None);
        assert_eq!(recovered(&cache(&[]), &cache(&[("a", "a2", 20)])), None);
        // Nothing new, or nothing at all, in what was left.
        for left in [old.as_str(), "", "   ", "{", "{}", &old[..old.len() - 3]] {
            assert_eq!(recovered(&old, left), None, "{left}");
        }
        // The cache itself is damaged.
        for damaged in ["", "{", "{}", &old[..old.len() - 3]] {
            assert_eq!(recovered(damaged, &format!("{old}   ")), Some(old.clone()), "{damaged}");
        }
    }

    #[test]
    fn keys_that_json_parse_moves_are_left_alone() {
        for key in ["0", "1", "4294967294"] {
            assert!(!plain_key(key), "{key}");
        }
        for key in ["", "01", "a-b-c", "uid.utid-login.windows.net-utid"] {
            assert!(plain_key(key), "{key}");
        }
    }

    #[test]
    fn a_new_account_and_an_old_one() {
        // {"tid":"T1","oid":"O1","name":"N"} and {"uid":"U","utid":"T"}
        let answer = |rt: &str| match json::parse(&format!(r#"{{"access_token":"parity-at","refresh_token":"{rt}","expires_in":3600,"id_token":"e30.eyJ0aWQiOiJUMSIsIm9pZCI6Ik8xIiwibmFtZSI6Ik4ifQ.x","client_info":"eyJ1aWQiOiJVIiwidXRpZCI6IlQifQ"}}"#)) {
            Ok(Json::Obj(answer)) => answer,
            _ => panic!("the test's own answer"),
        };
        let mut cache = Cache::from_text("c", "").unwrap();
        // Nobody of that name is signed in: nothing is stored on a refresh.
        assert_eq!(cache.store(&answer("parity-rt-1"), 1000, Some("U.T")), Err(Unknown));
        assert!(cache.is_empty());
        cache.store(&answer("parity-rt-1"), 1000, None).unwrap();
        cache.store(&answer("parity-rt-2"), 1000, Some("U.T")).unwrap();
        let mut again = cache.again().unwrap();
        assert_eq!(again.accounts().len(), 1);
        assert_eq!(again.refresh_token().unwrap(), ("parity-rt-2", "U.T"));
        assert!(!cache.to_text().contains("parity-rt-1"));
        again.remove(0);
        assert_eq!(again.again().unwrap().accounts().len(), 0);
        assert!(!again.to_text().contains("parity-"));
    }

    #[test]
    fn what_is_in_the_file_is_not_written_over_unless_it_is_damaged() {
        for damaged in ["", " ", "{", "{\"Account\":{", "[]", "null", "{}"] {
            assert!(matches!(Cache::held_in("c", damaged), Held::Damaged), "{damaged}");
        }
        for closed in [r#"{"RefreshToken":[]}"#, r#"{"Account":"x"}"#, &"[".repeat(300)] {
            assert!(matches!(Cache::held_in("c", closed), Held::Closed(_)), "{closed}");
        }
        // An account from before tenant profiles, which `read` does not take.
        let old = r#"{"Account":{"u.t-login.windows.net-t":{"home_account_id":"u.t"}},"RefreshToken":{"x":{"secret":"parity-rt-old"}},"More":[1]}"#;
        assert!(Cache::from_text("c", old).is_err());
        let Held::Cache(cache) = Cache::held_in("c", old) else { panic!("held") };
        assert_eq!(cache.to_text(), r#"{"Account":{"u.t-login.windows.net-t":{"home_account_id":"u.t"}},"RefreshToken":{"x":{"secret":"parity-rt-old"}},"More":[1],"AccessToken":{},"IdToken":{},"AppMetadata":{}}"#);
    }

}
