#!/usr/bin/env node
// Gives a parity case a made-up sign-in: ~/.onenote-cli/config.json and the
// MSAL token cache ~/.onenote-cli/msal-cache.json, as @azure/msal-node 2.x
// writes them after `onenote auth login`.
//
//   node rs/parity/auth.mjs <home> <what>[,<what>...]
//
// Everything in them is invented: the client id, the accounts, the tenants,
// and the tokens, which are the strings `parity-at-<who>` and
// `parity-rt-<who>` (the stand-in for Graph writes down only tokens of that
// form, see graph.mjs). Nothing here reads a real home directory, and <home>
// must be a parity run's.
//
// <what>:
//   config              config.json with the made-up client id
//   config-placeholder  config.json as the TypeScript writes it on a first run
//   config-authority    config.json with a client id and another authority
//   alice, bob          an account each (alice: work account; bob: personal),
//                       with an ID token, an access token for every scope the
//                       CLI asks for, valid until 2100, and a refresh token;
//                       in the order given
//   alice-no-idtoken    alice without her ID token
//   alice-no-name       alice whose ID token has no name
//   alice-outdated      alice in the account format of MSAL before tenant
//                       profiles (MSAL rewrites the file when it reads it)
//   alice-expired       alice whose access token expired an hour ago
//   alice-near          alice whose access token expires in two minutes
//   alice-refresh-due   alice whose access token is valid but due to be refreshed
//   alice-no-at         alice without an access token
//   alice-two-ats       alice with two access tokens that both fit
//   alice-other-client  alice signed in with another client id
//   alice-few-scopes    alice whose access token lacks Sites.Read.All
//   alice-back-in-time  alice whose access token was cached in the future
//   alice-other-names   alice-expired with every entry under another name of
//                       the sign-in service (login.microsoftonline.com)
//   alice-no-rt         alice-expired without a refresh token
//   alice-family        alice-expired with a client id of Microsoft's own family
//   alice-extras        alice-expired with fields and entries MSAL does not know
//                       in every section, one more section, and numbers and
//                       spaces written in ways of their own
//   alice-other-scopes  alice-expired and a second access token, for Mail.Read
//                       and User.Read only
//   alice-guest         alice-expired, a guest in a second tenant as well
//   spaced              the token cache with line breaks and indentation
//   bad-cache           a token cache that is not JSON
//   empty-cache         an empty token cache file

import fs from "node:fs";
import path from "node:path";

const [home, what = ""] = process.argv.slice(2);
if (!home || !/rustify-parity-/.test(home)) {
  console.error(`auth.mjs: ${home ?? "no directory"} is not inside a parity run's directory`);
  process.exit(1);
}
const dir = path.join(home, ".onenote-cli");
fs.mkdirSync(dir, { recursive: true });

export const CLIENT_ID = "11111111-2222-4333-8444-555555555555";
const OTHER_CLIENT = "99999999-8888-4777-8666-555555555555";
const AUTHORITY = "https://login.microsoftonline.com/common";
const SCOPES = "Notes.Read Notes.ReadWrite Notes.Read.All Notes.ReadWrite.All Files.Read Files.Read.All Files.ReadWrite Files.ReadWrite.All Sites.Read.All User.Read profile openid email";
const NOW = Math.floor(Date.now() / 1000);
const FAR = "4102444800"; // 2100-01-01
const CACHED = "1765000000";

const PEOPLE = {
  alice: {
    oid: "aaaaaaaa-0000-4000-8000-00000000a11c",
    tid: "cccccccc-0000-4000-8000-00000000c0de",
    username: "alice@contoso.example",
    name: "Alice Example",
  },
  bob: {
    oid: "00000000-0000-0000-0b0b-000000000b0b",
    tid: "9188040d-6c67-4c5b-b112-36a304b66dad",
    username: "bob@outlook.example",
    name: "Bob Example",
  },
};

const b64url = (text) => Buffer.from(text, "utf8").toString("base64").replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
const jwt = (claims) => `${b64url(JSON.stringify({ typ: "JWT", alg: "none" }))}.${b64url(JSON.stringify(claims))}.parity-signature`;

const cache = { Account: {}, IdToken: {}, AccessToken: {}, RefreshToken: {}, AppMetadata: {} };
let config;
let cacheText;

function addPerson(who, options = {}) {
  const p = PEOPLE[who];
  const client = options.client ?? CLIENT_ID;
  const env = options.env ?? "login.windows.net";
  const homeId = `${p.oid}.${p.tid}`;
  const accountKey = `${homeId}-${env}-${p.tid}`.toLowerCase();
  const profile = { tenantId: p.tid, localAccountId: p.oid, name: p.name, isHomeTenant: true };
  cache.Account[accountKey] = {
    home_account_id: homeId,
    environment: env,
    realm: p.tid,
    local_account_id: p.oid,
    username: p.username,
    authority_type: "MSSTS",
    name: p.name,
    client_info: b64url(JSON.stringify({ uid: p.oid, utid: p.tid })),
    ...(options.outdated ? {} : { tenantProfiles: [JSON.stringify(profile)] }),
  };
  if (!options.noIdToken) {
    const claims = { aud: client, iss: `https://login.microsoftonline.com/${p.tid}/v2.0`, iat: Number(CACHED), nbf: Number(CACHED), exp: Number(CACHED) + 3600, ...(options.noName ? {} : { name: p.name }), oid: p.oid, preferred_username: p.username, sub: `sub-${who}`, tid: p.tid, ver: "2.0" };
    cache.IdToken[`${homeId}-${env}-idtoken-${client}-${p.tid}---`.toLowerCase()] = {
      home_account_id: homeId,
      environment: env,
      credential_type: "IdToken",
      client_id: client,
      secret: jwt(claims),
      realm: p.tid,
    };
  }
  const accessTokens = options.noAt ? [] : options.twoAts ? [SCOPES, `${SCOPES} Mail.Read`] : [options.scopes ?? SCOPES];
  for (const target of accessTokens) {
    cache.AccessToken[`${homeId}-${env}-accesstoken-${client}-${p.tid}-${target}--`.toLowerCase()] = {
      home_account_id: homeId,
      environment: env,
      credential_type: "AccessToken",
      client_id: client,
      secret: `parity-at-${who}`,
      realm: p.tid,
      target,
      cached_at: options.cachedAt ?? CACHED,
      expires_on: options.expiresOn ?? FAR,
      extended_expires_on: options.expiresOn ?? FAR,
      ...(options.refreshOn ? { refresh_on: options.refreshOn } : {}),
      token_type: "Bearer",
    };
  }
  if (!options.noRt) cache.RefreshToken[`${homeId}-${env}-refreshtoken-${client}----`.toLowerCase()] = {
    home_account_id: homeId,
    environment: env,
    credential_type: "RefreshToken",
    client_id: client,
    secret: `parity-rt-${who}`,
  };
  cache.AppMetadata[`appmetadata-${env}-${client}`] = { client_id: client, environment: env, ...(options.family ? { family_id: "1" } : {}) };
}

const EXPIRED = String(NOW - 3600);
let spaces;
let extraSection;
let noMetadata = false;

for (const item of what.split(",").filter(Boolean)) {
  switch (item) {
    case "config":
      config = { clientId: CLIENT_ID, authority: AUTHORITY };
      break;
    case "config-placeholder":
      config = { clientId: "YOUR_CLIENT_ID", authority: AUTHORITY };
      break;
    case "config-authority":
      config = { clientId: CLIENT_ID, authority: "https://login.microsoftonline.com/organizations" };
      break;
    case "alice":
    case "bob":
      addPerson(item);
      break;
    case "alice-no-idtoken":
      addPerson("alice", { noIdToken: true });
      break;
    case "alice-no-name":
      addPerson("alice", { noName: true });
      break;
    case "alice-outdated":
      addPerson("alice", { outdated: true });
      break;
    case "alice-expired":
      addPerson("alice", { expiresOn: String(NOW - 3600) });
      break;
    case "bob-expired":
      addPerson("bob", { expiresOn: EXPIRED });
      break;
    case "alice-back-in-time":
      addPerson("alice", { cachedAt: String(NOW + 7200) });
      break;
    case "alice-other-names":
      addPerson("alice", { expiresOn: EXPIRED, env: "login.microsoftonline.com" });
      break;
    case "alice-no-rt":
      addPerson("alice", { expiresOn: EXPIRED, noRt: true });
      break;
    case "alice-family":
      addPerson("alice", { expiresOn: EXPIRED, family: true });
      break;
    case "alice-other-scopes": {
      addPerson("alice", { expiresOn: EXPIRED });
      const [[key, token]] = Object.entries(cache.AccessToken);
      const target = "Mail.Read User.Read";
      cache.AccessToken[key.replace(/-notes\.read .*--$/, `-${target.toLowerCase()}--`)] = { ...token, target, secret: "parity-at-mail" };
      const notShared = "Mail.Send openid profile";
      cache.AccessToken[key.replace(/-notes\.read .*--$/, `-${notShared.toLowerCase()}--`)] = { ...token, target: notShared, secret: "parity-at-send" };
      break;
    }
    case "alice-guest": {
      addPerson("alice", { expiresOn: EXPIRED });
      const [account] = Object.values(cache.Account);
      account.tenantProfiles.push(JSON.stringify({ tenantId: "dddddddd-0000-4000-8000-00000000beef", localAccountId: "dddddddd-0000-4000-8000-00000000a11c", name: "Alice (guest)", isHomeTenant: false }));
      break;
    }
    case "alice-extras": {
      addPerson("alice", { expiresOn: EXPIRED });
      for (const section of Object.values(cache)) for (const entry of Object.values(section)) Object.assign(entry, { x_note: "keep “me” / \\ é \u2028", x_list: [1, { b: null, a: true }], last_modification_time: "123" });
      Object.values(cache.Account)[0].tenantProfiles[0] = Object.values(cache.Account)[0].tenantProfiles[0].replace(/,/g, ", ");
      Object.values(cache.AccessToken)[0].refresh_on = EXPIRED;
      noMetadata = true;
      extraSection = { version: 3, big: 1e21, nested: { z: [] } };
      break;
    }
    case "spaced":
      spaces = 2;
      break;
    case "alice-near":
      addPerson("alice", { expiresOn: String(NOW + 120) });
      break;
    case "alice-refresh-due":
      addPerson("alice", { refreshOn: String(NOW - 60) });
      break;
    case "alice-no-at":
      addPerson("alice", { noAt: true });
      break;
    case "alice-two-ats":
      addPerson("alice", { twoAts: true });
      break;
    case "alice-other-client":
      addPerson("alice", { client: OTHER_CLIENT });
      break;
    case "alice-few-scopes":
      addPerson("alice", { scopes: SCOPES.replace(" Sites.Read.All", "") });
      break;
    case "bad-cache":
      cacheText = "{ not json";
      break;
    case "empty-cache":
      cacheText = "";
      break;
    default:
      console.error(`auth.mjs: what is ${item}?`);
      process.exit(1);
  }
}

if (config) fs.writeFileSync(path.join(dir, "config.json"), JSON.stringify(config, null, 2));
if (noMetadata) delete cache.AppMetadata;
if (extraSection) Object.assign(cache, { Unknown: extraSection });
const hasCache = Object.values(cache).some((section) => Object.keys(section).length > 0);
if (cacheText !== undefined) fs.writeFileSync(path.join(dir, "msal-cache.json"), cacheText);
else if (hasCache) fs.writeFileSync(path.join(dir, "msal-cache.json"), JSON.stringify(cache, null, spaces));
