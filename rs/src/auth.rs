//! Who is signed in, and the token for Microsoft Graph (src/auth.ts).
//!
//! The TypeScript asks MSAL (@azure/msal-node 2.16, msal-common 14.16) for
//! both, from ~/.onenote-cli/msal-cache.json. Here the cache is read as MSAL
//! reads it, for the shape MSAL itself writes after `onenote auth login`:
//! every key is the one MSAL makes for its entry, every account carries its
//! tenant profiles, every credential type is in its own section. Anything
//! else, and every situation in which MSAL would go to the network or change
//! the file, is `HandBack`:
//!
//! - no account, or no single access token that fits (MSAL starts the
//!   device-code sign-in, or refreshes);
//! - an access token that has expired, expires within ten minutes (MSAL
//!   refreshes five minutes before), is due to be refreshed (`refresh_on`),
//!   or was cached in the future (MSAL takes the clock for turned back);
//! - an account in the format before tenant profiles (MSAL rewrites it);
//! - two ID tokens for one tenant profile (MSAL deletes both);
//! - an authority other than https://login.microsoftonline.com/common.
//!
//! The token itself is never printed, logged or written anywhere. It goes
//! only into the Authorization header of a request to the Graph address
//! (graph.rs), as in the TypeScript.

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
const SCOPES: [&str; 9] = ["Notes.Read", "Notes.ReadWrite", "Notes.Read.All", "Notes.ReadWrite.All", "Files.Read", "Files.Read.All", "Files.ReadWrite", "Files.ReadWrite.All", "Sites.Read.All"];

/// MSAL refreshes a token this many seconds before it expires
/// (`tokenRenewalOffsetSeconds`); this hands back as many seconds earlier
/// again.
const RENEWAL: u64 = 300;
const MARGIN: u64 = 300;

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

/// The notice createPca prints for the placeholder client id, on stderr,
/// before `process.exit(1)`. The path is `path.join`'s, which on Linux and
/// macOS only needs the home directory to be written plainly (no `//`, no
/// `.` or `..` in it); on Windows it turns every `/` into `\`, which is not
/// reproduced.
pub fn notice() -> Result<String, HandBack> {
    if cfg!(windows) {
        return Err(HandBack);
    }
    let home = home()?.into_os_string().into_string().map_err(|_| HandBack)?;
    let trimmed = if home.len() > 1 { home.strip_suffix('/').unwrap_or(&home) } else { &home };
    if trimmed.contains("//") || trimmed.split('/').any(|part| part == "." || part == "..") || trimmed.is_empty() {
        return Err(HandBack);
    }
    let path = if trimmed == "/" { "/.onenote-cli/config.json".to_string() } else { format!("{trimmed}/.onenote-cli/config.json") };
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

fn now() -> Result<u64, HandBack> {
    std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d| d.as_secs()).map_err(|_| HandBack)
}

/// A key as `JSON.parse` keeps it, if no array index moves it to the front
/// of the object (and with it of MSAL's cache).
fn plain_key(key: &str) -> bool {
    !(!key.is_empty() && key.len() <= 10 && key.bytes().all(|b| b.is_ascii_digit()) && (key == "0" || !key.starts_with('0')))
}

/// What MSAL keeps in memory of the cache file, for the parts read here.
pub struct Cache {
    client_id: String,
    accounts: Vec<Account>,
    access_tokens: Vec<AccessToken>,
}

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
fn lower(text: &str) -> Result<String, HandBack> {
    if !text.is_ascii() {
        return Err(HandBack);
    }
    Ok(text.to_ascii_lowercase())
}

/// `generateCredentialKey` for an entry without claims hash or scheme.
fn credential_key(home: &str, environment: &str, credential_type: &str, client: &str, realm: &str, target: &str) -> Result<String, HandBack> {
    lower(&format!("{home}-{environment}-{credential_type}-{client}-{realm}-{target}--"))
}

impl Cache {
    /// The cache as MSAL reads it for this client id; an empty one when
    /// there is no file, or an empty one.
    pub fn read(client_id: &str) -> Result<Cache, HandBack> {
        let path = home()?.join(".onenote-cli").join("msal-cache.json");
        let content = read_text(&path)?.unwrap_or_default();
        if content.is_empty() {
            return Ok(Cache { client_id: client_id.to_string(), accounts: Vec::new(), access_tokens: Vec::new() });
        }
        let Ok(Json::Obj(cache)) = json::parse(&content) else { return Err(HandBack) };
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
        for (_, entry) in &refresh_tokens.0 {
            if text(entry, "credential_type")? != "RefreshToken" {
                return Err(HandBack);
            }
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
        Ok(Cache { client_id: client_id.to_string(), accounts: list, access_tokens: tokens })
    }

    pub fn accounts(&self) -> &[Account] {
        &self.accounts
    }

    /// What `acquireTokenSilent` gives for the first account, when it gives
    /// a cached token without going to the network.
    pub fn access_token(&self) -> Result<String, HandBack> {
        let account = self.accounts.first().ok_or(HandBack)?;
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
        let [token] = matching[..] else { return Err(HandBack) };
        let now = now()?;
        if token.cached_at > now || token.expires_on <= now + RENEWAL + MARGIN || token.refresh_on.is_some_and(|at| at <= now + MARGIN) {
            return Err(HandBack);
        }
        // Only what can go into a header as it is.
        if token.secret.is_empty() || !token.secret.bytes().all(|b| (0x21..0x7f).contains(&b)) {
            return Err(HandBack);
        }
        Ok(token.secret.clone())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn base64url_decodes_without_padding() {
        assert_eq!(base64url("eyJhIjoxfQ").as_deref(), Some(&b"{\"a\":1}"[..]));
        assert_eq!(base64url("YQ").as_deref(), Some(&b"a"[..]));
        assert_eq!(base64url("YWI").as_deref(), Some(&b"ab"[..]));
        assert_eq!(base64url("YWJj").as_deref(), Some(&b"abc"[..]));
        assert_eq!(base64url("Y"), None);
        assert_eq!(base64url("YW+j"), None);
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
}
