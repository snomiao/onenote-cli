#!/usr/bin/env node
// Writes the parity cases of the commands that talk to Microsoft Graph
// (rs/src/commands.rs) and to Microsoft's sign-in service (rs/src/login.rs):
// rs/parity-graph.json, and what the stand-in for Graph answers, rs/parity/graph/*.json.
//
//   node rs/parity-graph.gen.mjs           # rewrite them
//   node rs/parity-graph.gen.mjs --check   # fail if they are not what this file writes
//   node rs/parity-graph.gen.mjs --list    # print the case names, with who answers each
//
// Then, from the repository root (after `bun install` and a build of rs/):
//
//   node <rustify>/templates/parity/parity.mjs --cases rs/parity-graph.json \
//     --ts "node rs/parity/graph.mjs sh rs/parity/ts.sh" \
//     --rs "node rs/parity/graph.mjs rs/target/release/onenote-cli"
//   node <rustify>/templates/parity/parity.mjs --cases rs/parity-graph.json \
//     --rs "node rs/parity/graph.mjs rs/target/release/onenote-cli" --handback ONENOTE_CLI_PACKAGE_ROOT=src/index.ts
//
// and on Linux and macOS the same cases on a terminal, with
// rs/parity/terminal.py in front of both sides (`python3
// rs/parity/terminal.py node rs/parity/graph.mjs …`).
//
// Nothing here talks to Microsoft. Each case runs behind rs/parity/graph.mjs,
// a local HTTP server that both sides are pointed at (ONENOTE_GRAPH_BASE,
// src/graph-base.ts), and that answers from a file written here. The sign-in
// is made up (rs/parity/auth.mjs: an invented client id, accounts and
// tokens in the case's own empty HOME). With a valid made-up token the
// TypeScript's MSAL takes it from the cache and asks nobody; where it asks
// the sign-in service (a token that has expired, or is not there), the same
// server answers in Microsoft's place (ONENOTE_LOGIN_BASE, src/login-base.ts),
// and the token cache it leaves is compared byte for byte
// (rs/parity/login-cache.mjs).
//
// The `after` lines compare what each side asked Graph (the stand-in's log:
// method, address, Content-Type, the made-up token and the body, in the order
// they came: for a command that changes something, that is the proof that the
// change was made once and as the TypeScript makes it), what each left in
// the home directory, and the notebook list path resolution keeps in the
// package directory.
//
// A case that the binary hands back after it has asked Graph makes the
// JavaScript ask again; for those the log is compared as the set of
// requests (`sort -u`), the one difference between the two sides by
// design.

import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const GRAPH_DIR = path.join(HERE, "parity", "graph");
const outputs = new Map();
const write = (file, value) => outputs.set(file, `${JSON.stringify(value, null, 2)}\n`);

// ── the stand-in's data ──────────────────────────────────────────────────────

/** The address as fetch sends it, as the stand-in's key: `/me/…`, or `POST /me/…`. */
const at = (route) => {
  const [, method = "GET", path] = route.match(/^(?:([A-Z]+) )?(.*)$/s);
  const url = new URL(`http://127.0.0.1:1/v1.0${path}`);
  return `${method} ${url.pathname}${url.search}`;
};
const hex = (n, width) => n.toString(16).padStart(width, "0");
const guid = (n) => `${hex(n, 8)}-0000-4000-8000-${hex(n, 12)}`;

const HOST = "contoso-my.sharepoint.com";
const ALICE_SITE = `${HOST}:/personal/alice_contoso_example:`;
const SITE_ID = `${HOST},${guid(0x51)},${guid(0x52)}`;
const SITE = `/sites/${SITE_ID}`;
const DOCS = `https://${HOST}/personal/alice_contoso_example/Documents`;

const notebook = (n, name, { web, modified = "2026-03-01T10:00:00Z", ...more } = {}) => ({
  id: `1-${guid(n)}`,
  self: `https://graph.microsoft.com/v1.0/users/alice@contoso.example/onenote/notebooks/1-${guid(n)}`,
  createdDateTime: "2025-11-02T09:00:00Z",
  displayName: name,
  lastModifiedDateTime: modified,
  isDefault: false,
  userRole: "Owner",
  isShared: false,
  createdBy: { user: { id: "aaaaaaaa-0000-4000-8000-00000000a11c", displayName: "Alice Example" } },
  ...(web ? { links: { oneNoteClientUrl: { href: `onenote:${web}` }, oneNoteWebUrl: { href: web } } } : {}),
  ...more,
});
const WORK = notebook(0x101, "Work", { web: `${DOCS}/Notebooks/Work` });
const TEAM = notebook(0x102, "Team Notes", { web: `${DOCS}/Shared/Team%20Notes`, modified: "2026-02-11T08:00:00.1234567Z" });
const PERSONAL = notebook(0x103, "Personal", { web: "https://onedrive.live.com/redir.aspx?cid=0123456789abcdef&page=edit&resid=0123456789ABCDEF!123", modified: "2025-12-24T18:30:00Z" });
const SCRATCH = { id: `1-${guid(0x104)}`, displayName: "Scratch", createdDateTime: "2026-01-02T03:04:05Z" };
const NOTEBOOKS = [WORK, TEAM, PERSONAL, SCRATCH];
const list = (value) => ({ json: { "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('alice%40contoso.example')/onenote/notebooks", value } });

const SECTION_GUID = guid(0x201);
const OTHER_SECTION_GUID = guid(0x202);
const section = (n, name, parent, { file = guid(n), braces = true } = {}) => ({
  id: `1-${guid(n)}`,
  displayName: name,
  createdDateTime: "2025-11-03T10:00:00Z",
  lastModifiedDateTime: "2026-03-02T11:00:00Z",
  isDefault: false,
  pagesUrl: `https://graph.microsoft.com/v1.0${SITE}/onenote/sections/1-${guid(n)}/pages`,
  parentNotebook: { id: parent.id, displayName: parent.displayName },
  links: {
    oneNoteClientUrl: { href: `onenote:${DOCS}/Notebooks/${encodeURIComponent(parent.displayName)}/${encodeURIComponent(name)}.one#section-id=${braces ? `{${file.toUpperCase()}}` : file.toUpperCase()}&end` },
    oneNoteWebUrl: { href: `https://${HOST}/personal/alice_contoso_example/_layouts/15/Doc.aspx?sourcedoc={${guid(0x300 + n)}}&action=edit&wd=target%28${encodeURIComponent(name)}.one%7C${file}%2F%29` },
  },
});
const MEETINGS = section(0x201, "Meetings", WORK, { file: SECTION_GUID });
const TEAM_MEETINGS = section(0x202, "Meetings", TEAM, { file: OTHER_SECTION_GUID });
const PROJECTS = section(0x203, "Projects", WORK);
const QA = section(0x204, "Q&A 'Ideas' list", WORK);
const UMLAUT = section(0x205, "Notizen über", WORK);
const DUP_A = section(0x206, "Dup", WORK);
const DUP_B = section(0x207, "Dup", WORK);
const GROUP = { id: `1-${guid(0x2a1)}`, displayName: "Archive", createdDateTime: "2025-10-01T00:00:00Z", lastModifiedDateTime: "2026-01-20T12:00:00Z", parentNotebook: { id: WORK.id } };

const page = (n, title, modified = "2026-03-03T09:15:00Z", braces = true) => ({
  id: `1-${hex(n, 32)}!${(n % 9) + 1}-${SECTION_GUID}`,
  title,
  createdDateTime: "2026-01-05T08:00:00Z",
  lastModifiedDateTime: modified,
  contentUrl: `https://graph.microsoft.com/v1.0${SITE}/onenote/pages/1-${hex(n, 32)}!${(n % 9) + 1}-${SECTION_GUID}/content`,
  level: 0,
  order: n % 10,
  links: {
    oneNoteClientUrl: { href: `onenote:${DOCS}/Notebooks/Work/Meetings.one#${encodeURIComponent(title)}&section-id=${braces ? `{${SECTION_GUID}}` : SECTION_GUID}&page-id=${braces ? `{${guid(n)}}` : guid(n)}&end` },
    oneNoteWebUrl: { href: `https://${HOST}/personal/alice_contoso_example/_layouts/15/Doc.aspx?sourcedoc={${guid(0x501)}}&action=edit&wd=target%28Meetings.one%7C${SECTION_GUID}%2F${encodeURIComponent(title)}%7C${guid(n)}%2F%29` },
  },
});
const RETRO = page(0x401, "Retro");
const WEEKLY = page(0x402, "Weekly sync", "2026-03-04T07:00:00Z");
const PLAN = page(0x403, "Plan (v2)");
const UNTITLED = { ...page(0x404, ""), title: "" };
const PAGES = [WEEKLY, RETRO, PLAN, UNTITLED];
// Two of a name. OneNote writes the ids in a client address in braces,
// which the TypeScript's pattern does not read: it takes the first. Without
// the braces it finds the one the address names.
const TWIN_A = page(0x405, "Twin");
const TWIN_B = page(0x406, "Twin");
const TWIN_A_PLAIN = page(0x405, "Twin", undefined, false);
const TWIN_B_PLAIN = page(0x406, "Twin", undefined, false);
const MEETINGS_PLAIN = section(0x201, "Meetings", WORK, { file: SECTION_GUID, braces: false });
const TEAM_MEETINGS_PLAIN = section(0x202, "Meetings", TEAM, { file: OTHER_SECTION_GUID, braces: false });

const filterNotebook = (name) => `?$filter=displayName eq '${name.replace(/'/g, "''")}'&$select=id,displayName&$top=50`;
const filterSection = (name) => `?$filter=displayName eq '${name.replace(/'/g, "''")}'&$expand=parentNotebook($select=id)&$select=id,displayName,links&$top=50`;
const filterSectionByUrl = (name) => `?$filter=displayName eq '${name.replace(/'/g, "''")}'&$select=id,displayName,links&$top=50`;
const filterPage = (title) => `?$filter=title eq '${title.replace(/'/g, "''")}'&$select=id,title,links&$top=50`;

/** One answer for each address: the stand-in's file of a scenery. */
function routes(entries) {
  const out = {};
  for (const [route, reply] of entries) out[at(route)] = [].concat(reply);
  return out;
}
const ok = (json) => ({ json });
const CONTOSO = routes([
  ["/me/onenote/notebooks", list(NOTEBOOKS)],
  ["/me/onenote/sections", ok({ value: [MEETINGS, TEAM_MEETINGS, PROJECTS, QA, UMLAUT] })],
  ["/me/onenote/sectionGroups", ok({ value: [GROUP] })],
  ["/me/onenote/pages", ok({ value: PAGES })],
  [`/me/onenote/notebooks/${WORK.id}`, ok(WORK)],
  [`/me/onenote/notebooks/${SCRATCH.id}/sections`, ok({ value: [] })],
  [`/me/onenote/notebooks/${SCRATCH.id}/sectionGroups`, ok({ value: [] })],
  [`/me/onenote/sections/${MEETINGS.id}`, ok(MEETINGS)],
  [`/me/onenote/sections/0-${SECTION_GUID}`, ok(MEETINGS)],
  [`/me/onenote/sections/${MEETINGS.id}/pages`, ok({ value: PAGES })],
  [`/me/onenote/pages/${RETRO.id}`, ok(RETRO)],
  [`/sites/${ALICE_SITE}?$select=id`, ok({ "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#sites(id)/$entity", id: SITE_ID })],
  [`${SITE}/onenote/notebooks${filterNotebook("Work")}`, ok({ value: [{ id: WORK.id, displayName: "Work" }] })],
  [`${SITE}/onenote/notebooks${filterNotebook("Team Notes")}`, ok({ value: [{ id: TEAM.id, displayName: "Team Notes" }] })],
  [`${SITE}/onenote/notebooks/${WORK.id}`, ok(WORK)],
  [`${SITE}/onenote/notebooks/${TEAM.id}`, ok(TEAM)],
  [`${SITE}/onenote/notebooks/${WORK.id}/sections`, ok({ value: [MEETINGS, PROJECTS, QA, UMLAUT] })],
  [`${SITE}/onenote/notebooks/${TEAM.id}/sections`, ok({ value: [TEAM_MEETINGS] })],
  [`${SITE}/onenote/notebooks/${WORK.id}/sectionGroups`, ok({ value: [GROUP] })],
  [`${SITE}/onenote/sections${filterSection("Meetings")}`, ok({ value: [TEAM_MEETINGS, MEETINGS] })],
  [`${SITE}/onenote/sections${filterSection("Q&A 'Ideas' list")}`, ok({ value: [QA] })],
  [`${SITE}/onenote/sections${filterSection("Notizen über")}`, ok({ value: [UMLAUT] })],
  [`${SITE}/onenote/sections${filterSection("Dup")}`, ok({ value: [DUP_A, DUP_B] })],
  [`${SITE}/onenote/sections${filterSection("Nope")}`, ok({ value: [] })],
  [`${SITE}/onenote/sections${filterSectionByUrl("Meetings")}`, ok({ value: [MEETINGS, TEAM_MEETINGS] })],
  [`${SITE}/onenote/sections/${MEETINGS.id}`, ok(MEETINGS)],
  [`${SITE}/onenote/sections/${MEETINGS.id}/pages`, ok({ value: PAGES })],
  [`${SITE}/onenote/sections/${QA.id}/pages`, ok({ value: [] })],
  [`${SITE}/onenote/sections/${UMLAUT.id}/pages`, ok({ value: [PLAN] })],
  [`${SITE}/onenote/sections/${MEETINGS.id}/pages${filterPage("Retro")}`, ok({ value: [RETRO] })],
  [`${SITE}/onenote/sections/${MEETINGS.id}/pages${filterPage("Plan (v2)")}`, ok({ value: [PLAN] })],
  [`${SITE}/onenote/sections/${MEETINGS.id}/pages${filterPage("Twin")}`, ok({ value: [TWIN_A, TWIN_B] })],
  [`${SITE}/onenote/sections/${MEETINGS.id}/pages${filterPage("Nope")}`, ok({ value: [] })],
  [`${SITE}/onenote/pages/${RETRO.id}`, ok(RETRO)],
  [`${SITE}/onenote/pages/${PLAN.id}`, ok(PLAN)],
  [`${SITE}/onenote/pages/${TWIN_A.id}`, ok(TWIN_A)],
  [`${SITE}/onenote/pages/${TWIN_B.id}`, ok(TWIN_B)],
  [`${SITE}/onenote/sections/${TEAM_MEETINGS.id}`, ok(TEAM_MEETINGS)],
  [`${SITE}/onenote/sections/${TEAM_MEETINGS.id}/pages`, ok({ value: [WEEKLY] })],
]);

/** Each scenery, written to rs/parity/graph/<name>.json. */
const SCENES = { contoso: CONTOSO };
/** A scenery that answers the notebook list with `reply` (or replies), and otherwise as contoso. */
function scene(name, entries) {
  if (SCENES[name]) throw new Error(`two sceneries are called ${name}`);
  SCENES[name] = { ...CONTOSO, ...routes(entries) };
  return name;
}
const notebooksAnswer = (name, reply) => scene(name, [["/me/onenote/notebooks", reply]]);
const graphError = (status, code, message, headers) => ({ status, ...(headers ? { headers } : {}), json: { error: { code, message, innerError: { date: "2026-03-08T09:05:07", "request-id": guid(0x999), "client-request-id": guid(0x998) } } } });

// ── cases ────────────────────────────────────────────────────────────────────

const ROOT = '"$ONENOTE_CLI_PACKAGE_ROOT"';
const LOG = "<ROOT>/graph.log";
const CACHE = `${ROOT}/.onenote/notebooks.json`;
/** What a case leaves behind: Graph's log, the home directory's files, the notebook list. */
const AFTER = [`cat "${LOG}"`, "ls -A <CWD>", `node "<REPO>/rs/parity/files.mjs" <HOME>/.onenote-cli`, `node "<REPO>/rs/parity/notebooks-cache.mjs" show ${CACHE}`];
const AFTER_AGAIN = [`sort -u "${LOG}"`, ...AFTER.slice(1)];

const main = [];
const YARGS = "a command line Rust does not read; yargs does";

/**
 * One case. `sign` is what rs/parity/auth.mjs puts in HOME ("" for nothing),
 * `graph` the scenery, `cache` a notebook list to start from ([minutes old,
 * the list]), `again` that the binary hands it back after asking Graph (on
 * some system), `shows` directories whose files are compared as well.
 */
function make(into, name, args, { sign = "config,alice", graph = "contoso", env = {}, files, setup = [], cache, again, shows, tokens, normalize, handback, skip } = {}) {
  const lines = ['sh "<REPO>/rs/parity/package.sh"'];
  if (sign) lines.push(`node "<REPO>/rs/parity/auth.mjs" "<HOME>" ${sign}`);
  if (cache) {
    const [minutes, notebooks] = cache;
    const file = `cache-${notebooks.name}`;
    write(path.join(GRAPH_DIR, `${file}.json`), notebooks.list);
    lines.push(`node "<REPO>/rs/parity/notebooks-cache.mjs" write ${CACHE} ${minutes} "<REPO>/rs/parity/graph/${file}.json"`);
  }
  lines.push(...setup);
  if (into.some((c) => c.name === name)) throw new Error(`two cases are called ${name}`);
  into.push({
    name,
    args,
    env: { ONENOTE_PARITY_GRAPH: `<REPO>/rs/parity/graph/${graph}.json`, ONENOTE_PARITY_GRAPH_LOG: LOG, ...env },
    ...(files ? { files } : {}),
    setup: lines,
    after: [...(again ? AFTER_AGAIN : AFTER), ...(tokens ? ['node "<REPO>/rs/parity/login-cache.mjs" <HOME>'] : []), ...(shows ? [`node "<REPO>/rs/parity/show.mjs" ${shows.map((dir) => `"${dir}"`).join(" ")}`] : [])],
    ...(handback ? { handback } : {}),
    ...(normalize ? { normalize } : {}),
    ...(skip ? { skip } : {}),
  });
}
const add = (name, args, options) => make(main, name, args, options);
const back = (name, why, args, options) => make(main, name, args, { ...options, handback: why });

const FULL = { name: "full", list: NOTEBOOKS.map((n) => ({ id: n.id, displayName: n.displayName, webUrl: n.links?.oneNoteWebUrl?.href, lastModifiedDateTime: n.lastModifiedDateTime })) };
const WITHOUT_WORK = { name: "without-work", list: FULL.list.filter((n) => n.displayName !== "Work") };
const PLACEHOLDER_ON_WINDOWS = { win32: "the notice names the configuration file, which path.join spells with backslashes there; not reproduced" };

// auth whoami / auth list: the accounts, from the token cache.
add("auth whoami: one account", ["auth", "whoami"]);
add("auth whoami: two accounts", ["auth", "whoami"], { sign: "config,alice,bob" });
add("auth whoami: the other order", ["auth", "whoami"], { sign: "config,bob,alice" });
add("auth list: two accounts", ["auth", "list"], { sign: "config,alice,bob" });
add("auth ls: one account", ["auth", "ls"]);
add("auth whoami: an empty token cache", ["auth", "whoami"], { sign: "config,empty-cache" });
add("auth list: an empty token cache", ["auth", "list"], { sign: "config,empty-cache" });
add("auth whoami: no token cache", ["auth", "whoami"], { sign: "config" });
add("auth list: no token cache", ["auth", "list"], { sign: "config" });
add("auth whoami: an account without its ID token", ["auth", "whoami"], { sign: "config,alice-no-idtoken" });
add("auth whoami: an ID token without a name", ["auth", "whoami"], { sign: "config,alice-no-name" });
add("auth list: an ID token without a name", ["auth", "list"], { sign: "config,alice-no-name,bob" });
add("auth whoami: an access token that has expired", ["auth", "whoami"], { sign: "config,alice-expired" });
add("auth whoami: the client id from ONENOTE_CLIENT_ID, no config.json", ["auth", "whoami"], { sign: "alice", env: { ONENOTE_CLIENT_ID: "11111111-2222-4333-8444-555555555555" } });
add("auth whoami: another client id in ONENOTE_CLIENT_ID", ["auth", "whoami"], { sign: "config,alice", env: { ONENOTE_CLIENT_ID: "99999999-8888-4777-8666-555555555555" } });
add("auth whoami: LANG=de_DE.UTF-8", ["auth", "whoami"], { env: { LANG: "de_DE.UTF-8" } });
make(main, "auth whoami: the placeholder client id", ["auth", "whoami"], { sign: "config-placeholder", handback: PLACEHOLDER_ON_WINDOWS });
make(main, "notebooks list: the placeholder client id", ["notebooks", "list"], { sign: "config-placeholder", handback: PLACEHOLDER_ON_WINDOWS });
back("auth whoami: no config.json", "the TypeScript writes one first", ["auth", "whoami"], { sign: "" });
back("auth whoami: an account in MSAL's format before tenant profiles", "MSAL rewrites the token cache", ["auth", "whoami"], { sign: "config,alice-outdated" });
back("auth whoami: a token cache that is not JSON", "MSAL reads it as empty; not reproduced", ["auth", "whoami"], { sign: "config,bad-cache" });
back("auth whoami: another authority", "only the common authority is read", ["auth", "whoami"], { sign: "config-authority,alice" });
add("auth whoami: --json", ["auth", "whoami", "--json"]);
add("auth list: a word more", ["auth", "list", "all"]);

// notebooks list
add("notebooks list", ["notebooks", "list"]);
add("notebooks ls", ["notebooks", "ls"]);
add("notebooks list: --json", ["notebooks", "list", "--json"]);
add("notebooks list: --limit 2", ["notebooks", "list", "--limit", "2"]);
add("notebooks list: --limit=1 --json", ["notebooks", "list", "--limit=1", "--json"]);
add("notebooks list: --limit 0", ["notebooks", "list", "--limit", "0"]);
add("notebooks list: the second account's token is not used", ["notebooks", "list"], { sign: "config,bob,alice" });
add("notebooks list: an empty list", ["notebooks", "list"], { graph: notebooksAnswer("no-notebooks", ok({ value: [] })) });
add("notebooks list: an answer without a list", ["notebooks", "list"], { graph: notebooksAnswer("no-value", ok({ "@odata.context": "x" })) });
add("notebooks list: --json of an answer without a list", ["notebooks", "list", "--json"], { graph: "no-value" });
const ODD = [
  { displayName: null, title: "Only a title", lastModifiedDateTime: null, createdDateTime: "2026-01-01T00:00:00Z" },
  {},
  { displayName: 42, lastModifiedDateTime: 1700000000000 },
  { displayName: true, lastModifiedDateTime: "2026" },
  { displayName: "Eng", webUrl: "https://contoso.sharepoint.com/sites/eng/Shared%20Documents/Notebooks/Eng" },
  { displayName: "Moved", links: { oneNoteWebUrl: { href: null }, oneNoteClientUrl: { href: `${DOCS}/Archive/2025/Moved` } } },
  { displayName: "Nested\tname   é 😀", links: { oneNoteWebUrl: { href: "https://h.example/a%zz/b" } }, lastModifiedDateTime: "2026-03-01T10:00:00Z" },
  { displayName: "Numbers", n: [1e21, 1e-7, -0, 0.1, 123456789012345680000, 5e-324], nested: { a: [], b: {}, c: [{}], "\u0000": "\u001f\"\\" } },
  null,
  "a string",
];
add("notebooks list: items of every shape", ["notebooks", "list"], { graph: notebooksAnswer("odd", ok({ value: ODD })) });
add("notebooks list: --json of items of every shape", ["notebooks", "list", "--json"], { graph: "odd" });
add("ls: items of every shape", ["ls"], { graph: "odd" });
back("notebooks list: a notebook with only a client address", "the address is onenote:https://…, which jsurl.rs does not take apart", ["notebooks", "list"], {
  graph: notebooksAnswer("client-only", ok({ value: [{ displayName: "C", links: { oneNoteClientUrl: { href: `onenote:${DOCS}/Notebooks/C` } } }] })),
  again: true,
});
back("notebooks list: an address that is a number", "only text is taken as an address", ["notebooks", "list"], { graph: notebooksAnswer("number-url", ok({ value: [{ displayName: "N", webUrl: 5 }] })), again: true });
back("notebooks list: a list that is not a list", "the TypeScript fails on it with a TypeError", ["notebooks", "list"], { graph: notebooksAnswer("value-object", ok({ value: { a: 1 } })), again: true });
back("notebooks list: an answer that is not JSON", "bun's message for it is not reproduced", ["notebooks", "list"], { graph: notebooksAnswer("not-json", { body: "{ not json" }), again: true });
back("notebooks list: a redirect", "fetch follows it", ["notebooks", "list"], {
  graph: scene("redirect", [
    ["/me/onenote/notebooks", { status: 302, headers: { location: "/v1.0/me/onenote/notebooks-moved" } }],
    ["/me/onenote/notebooks-moved", list([WORK])],
  ]),
  again: true,
});
back("notebooks list: the connection is dropped", "fetch's error for it is not reproduced", ["notebooks", "list"], { graph: notebooksAnswer("dropped", { drop: true }), again: true });
back("notebooks list: the 5000-item limit", "the TypeScript then asks OneDrive (for sections and section groups)", ["notebooks", "list"], {
  graph: notebooksAnswer("limit-5000", graphError(400, "10008", "The number of maximum items is exceeded.")),
  again: true,
});

// Graph's errors and retries
add("notebooks list: 401", ["notebooks", "list"], { graph: notebooksAnswer("status-401", graphError(401, "InvalidAuthenticationToken", "Access token has expired or is not yet valid.")) });
add("notebooks list: 403", ["notebooks", "list"], { graph: notebooksAnswer("status-403", graphError(403, "40004", "The user does not have access to this notebook.")) });
add("notebooks list: 404", ["notebooks", "list"], { graph: notebooksAnswer("status-404", graphError(404, "itemNotFound", "The resource could not be found.")) });
add("notebooks list: 500 with an HTML page", ["notebooks", "list"], { graph: notebooksAnswer("status-500", { status: 500, headers: { "content-type": "text/html" }, body: "<html><body>Internal Server Error</body></html>" }) });
add("notebooks list: 503 without a message", ["notebooks", "list"], { graph: notebooksAnswer("status-503", { status: 503, json: { error: { code: "serviceNotAvailable" } } }) });
add("notebooks list: 502 with an empty body", ["notebooks", "list"], { graph: notebooksAnswer("status-502", { status: 502, body: "" }) });
add("notebooks list: an error that is not an object", ["notebooks", "list"], { graph: notebooksAnswer("status-400-text", { status: 400, json: { error: "bad request" } }) });
add("notebooks list: an error with a number for a message", ["notebooks", "list"], { graph: notebooksAnswer("status-400-number", { status: 400, json: { error: { code: 7, message: 12.5 } } }) });
add("notebooks list: null", ["notebooks", "list"], { graph: notebooksAnswer("status-400-null", { status: 400, body: "null" }) });
add("notebooks list: 429 with Retry-After, then the list", ["notebooks", "list"], { graph: notebooksAnswer("retry-after", [{ status: 429, headers: { "retry-after": "1" }, json: { error: { code: "TooManyRequests", message: "Slow down" } } }, list([WORK, SCRATCH])]) });
add("notebooks list: 429 without Retry-After, then the list", ["notebooks", "list"], { graph: notebooksAnswer("retry-backoff", [{ status: 429, body: "" }, list([WORK])]) });
add("notebooks list: 429 with a Retry-After that is no number, then the list", ["notebooks", "list"], {
  graph: notebooksAnswer("retry-date", [{ status: 429, headers: { "retry-after": "Wed, 21 Oct 2026 07:28:00 GMT" }, body: "" }, list([WORK])]),
});
add("notebooks list: 429 six times", ["notebooks", "list"], { graph: notebooksAnswer("retry-out", { status: 429, headers: { "retry-after": "1" }, json: { error: { code: "TooManyRequests", message: "Too many requests" } } }) });
add("notebooks get: 404", ["notebooks", "get", `1-${guid(0x1ff)}`]);
add("notebooks list: an error under LC_ALL=ja_JP.UTF-8", ["notebooks", "list"], { graph: "status-404", env: { LC_ALL: "ja_JP.UTF-8" } });
add("notebooks list: an error under LANG=de_DE.UTF-8", ["notebooks", "list"], { graph: "status-404", env: { LANG: "de_DE.UTF-8" } });
add("notebooks list: LANG=de_DE.UTF-8", ["notebooks", "list"], { env: { LANG: "de_DE.UTF-8" } });
add("notebooks list: an error under LANG=en_US.UTF-8", ["notebooks", "list"], { graph: "status-404", env: { LANG: "en_US.UTF-8" } });

// What hands the whole command back before anything is asked.
back("notebooks list: ONENOTE_CLI_NO_NATIVE=1", "the user's way out", ["notebooks", "list"], { env: { ONENOTE_CLI_NO_NATIVE: "1" } });
back("notebooks list: HTTPS_PROXY", "fetch goes through a proxy the binary does not use", ["notebooks", "list"], { env: { HTTPS_PROXY: "http://127.0.0.1:9" } });
back("notebooks list: a .env here that names ONENOTE_", "bun loads it, and it could set the client id", ["notebooks", "list"], { files: { ".env": "ONENOTE_CACHE_DIR=/nowhere\n" } });
add("notebooks list: --help", ["notebooks", "list", "--help"]);
back("notebooks list: --json twice", YARGS, ["notebooks", "list", "--json", "--json"]);
back("notebooks list: --limit 2.5", YARGS, ["notebooks", "list", "--limit", "2.5"]);
add("notebooks list: a word more", ["notebooks", "list", "Work"]);
add("notebooks get: a number", ["notebooks", "get", "1e3"]);

// ls: the notebooks, a notebook's sections, a section's pages
add("ls", ["ls"]);
add("list", ["list"]);
add("ls Work: sections, by way of the SharePoint site", ["ls", "Work"]);
add("list Work/: a slash at the end", ["list", "Work/"]);
add("ls 'Work': in quotes", ["ls", "'Work'"]);
add("ls Work/Meetings: pages", ["ls", "Work/Meetings"]);
add("ls Team Notes/Meetings: the section of the other notebook", ["ls", "Team Notes/Meetings"]);
add("ls Work/Q&A 'Ideas' list: quotes in a section's name", ["ls", "Work/Q&A 'Ideas' list"]);
// normalizeRef takes a quote off the end of the whole path, and with it the
// section's last character: the lookup finds nothing, and its 404 sends the
// TypeScript to the files of onenote sync.
back("ls Work/Q&A 'Ideas': a quote at the end of the path is taken off", "the TypeScript looks in the files of onenote sync", ["ls", "Work/Q&A 'Ideas'"], { again: true });
add("ls Work/Notizen über: a section's name beyond ASCII", ["ls", "Work/Notizen über"]);
add("ls Scratch: a notebook without an address", ["ls", "Scratch"]);
add("ls Work/Meetings/Retro: a page is no container", ["ls", "Work/Meetings/Retro"]);
add("ls a/b/c/d without signing in", ["ls", "a/b/c/d"], { sign: "" });
add("ls Nope: no such notebook", ["ls", "Nope"]);
add("ls Personal: a notebook on OneDrive for consumers", ["ls", "Personal"]);
add("ls Work/Nope: no such section", ["ls", "Work/Nope"]);
add("ls Work/Dup: two sections of that name", ["ls", "Work/Dup"]);
add("ls Dup: two notebooks of that name", ["ls", "Dup"], {
  graph: notebooksAnswer("dup", list([WORK, { ...SCRATCH, displayName: "Dup" }, { ...TEAM, displayName: "Dup" }])),
});
add("ls Work: from the notebook list of an hour ago", ["ls", "Work"], { cache: [60, FULL] });
add("ls Work: the notebook list is two days old", ["ls", "Work"], { cache: [2 * 24 * 60, FULL] });
add("ls Work: the notebook list does not have it", ["ls", "Work"], { cache: [60, WITHOUT_WORK] });
add("ls Work: the notebook list is not JSON", ["ls", "Work"], { setup: [`mkdir -p ${ROOT}/.onenote && printf '{ not json' > ${CACHE}`] });
back("ls Work: the notebook list's time in another form", "Date.parse reads it its own way", ["ls", "Work"], { setup: [`mkdir -p ${ROOT}/.onenote && printf '{"cachedAt":"2026-03-08","notebooks":[]}' > ${CACHE}`] });
back("ls Work/Meetings: the section lookup is not found", "the TypeScript looks in the files of onenote sync", ["ls", "Work/Meetings"], {
  graph: scene("section-404", [[`${SITE}/onenote/sections${filterSection("Meetings")}`, graphError(404, "itemNotFound", "Not found")]]),
  again: true,
});
add("ls: a number", ["ls", "2026"]);
add("ls: help", ["ls", "help"]);
add("ls: two paths", ["ls", "Work", "Meetings"]);

// notebooks get
add("notebooks get: an ID", ["notebooks", "get", WORK.id]);
add("notebooks get: a name", ["notebooks", "get", "Work"]);
add("notebooks get: a name with a blank", ["notebooks", "get", "Team Notes"]);
add("notebooks get: a path to a section", ["notebooks", "get", "Work/Meetings"]);
add("notebooks get: the notebook's address", ["notebooks", "get", WORK.links.oneNoteWebUrl.href]);
add("notebooks get: an address with the ID in it", ["notebooks", "get", `https://graph.microsoft.com/v1.0/me/onenote/notebooks/${WORK.id}`]);
add("notebooks get: an address on OneDrive for consumers", ["notebooks", "get", PERSONAL.links.oneNoteWebUrl.href]);
add("notebooks get: Scratch has no ID route", ["notebooks", "get", "Scratch"]);
back("notebooks get: an address with a bad escape", "decodeURIComponent throws; its message is the runtime's", ["notebooks", "get", "https://contoso-my.sharepoint.com/personal/x/Documents/100%"]);
add("notebooks get: nothing", ["notebooks", "get"]);

// sections
add("sections list", ["sections", "list"]);
add("sections ls Work", ["sections", "ls", "Work"]);
add("sections list -n Work", ["sections", "list", "-n", "Work"]);
add("sections list --notebook=Work --json", ["sections", "list", "--notebook=Work", "--json"]);
add("sections list --notebook-id Team Notes --limit 1", ["sections", "list", "--notebook-id", "Team Notes", "--limit", "1"]);
add("sections list: the positional before --notebook", ["sections", "list", "Scratch", "--notebook", "Work"]);
add("sections get: an ID", ["sections", "get", MEETINGS.id]);
add("sections get: a path", ["sections", "get", "Work/Meetings"]);
add("sections get: the section's address", ["sections", "get", MEETINGS.links.oneNoteWebUrl.href]);
add("sections get: an address with only the section's file", ["sections", "get", `https://onedrive.live.com/edit.aspx?resid=1&sourcedoc=%7B${SECTION_GUID}%7D&file=Meetings.one`]);
add("sections get: a notebook is no section", ["sections", "get", "Work"]);
add("sections get: an address without a section", ["sections", "get", "https://onedrive.live.com/redir.aspx?cid=1"]);
back("sections list -n: two filters", YARGS, ["sections", "list", "-n", "Work", "--notebook", "Team Notes"]);
back("sections list: the 5000-item limit", "the TypeScript then lists the notebook's files on OneDrive", ["sections", "list", "Work"], {
  graph: scene("sections-5000", [[`${SITE}/onenote/notebooks/${WORK.id}/sections`, graphError(400, "20102", "The maximum number of items has been exceeded.")]]),
  again: true,
});

// section-groups
add("section-groups list", ["section-groups", "list"]);
add("section-groups ls Work", ["section-groups", "ls", "Work"]);
add("section-groups list -n Scratch --json", ["section-groups", "list", "-n", "Scratch", "--json"]);
add("section-groups list Nope", ["section-groups", "list", "Nope"]);

// pages
add("pages list", ["pages", "list"]);
add("pages list Work/Meetings", ["pages", "list", "Work/Meetings"]);
add("pages ls -s Work/Meetings --limit 2", ["pages", "ls", "-s", "Work/Meetings", "--limit", "2"]);
add("pages list --section-id an ID --json", ["pages", "list", "--section-id", MEETINGS.id, "--json"]);
add("pages get: a path", ["pages", "get", "Work/Meetings/Retro"]);
add("pages get: an ID", ["pages", "get", RETRO.id]);
add("pages get: the page's address", ["pages", "get", RETRO.links.oneNoteWebUrl.href]);
add("pages get: an address with an escaped parenthesis", ["pages", "get", `https://${HOST}/personal/alice_contoso_example/_layouts/15/Doc.aspx?sourcedoc={${guid(0x501)}}&action=edit&wd=target%28Meetings.one%7C${SECTION_GUID}%2FPlan%20%5C%28v2%5C%29%7C${guid(0x403)}%2F%29`]);
const TWIN_URL = `https://${HOST}/personal/alice_contoso_example/_layouts/15/Doc.aspx?sourcedoc={${guid(0x501)}}&action=edit&wd=target%28Meetings.one%7C${SECTION_GUID}%2FTwin%7C${guid(0x406)}%2F%29`;
add("pages get: two pages of that title, ids in braces: the first", ["pages", "get", TWIN_URL]);
add("pages get: two pages of that title, told apart by the address", ["pages", "get", TWIN_URL], {
  graph: scene("plain-client-urls", [
    [`${SITE}/onenote/sections${filterSectionByUrl("Meetings")}`, ok({ value: [TEAM_MEETINGS_PLAIN, MEETINGS_PLAIN] })],
    [`${SITE}/onenote/sections/${MEETINGS.id}/pages${filterPage("Twin")}`, ok({ value: [TWIN_A_PLAIN, TWIN_B_PLAIN] })],
  ]),
});
add("sections get: two sections of that name, ids in braces: the first", ["sections", "get", MEETINGS.links.oneNoteWebUrl.href], {
  graph: scene("team-first", [[`${SITE}/onenote/sections${filterSectionByUrl("Meetings")}`, ok({ value: [TEAM_MEETINGS, MEETINGS] })]]),
});
add("sections get: two sections of that name, told apart by the address", ["sections", "get", MEETINGS.links.oneNoteWebUrl.href], { graph: "plain-client-urls" });
add("pages get: two pages of that title by path", ["pages", "get", "Work/Meetings/Twin"]);
add("pages get: no such page", ["pages", "get", "Work/Meetings/Nope"]);
add("pages get: a section is no page", ["pages", "get", "Work/Meetings"]);
add("pages get: an address without a page", ["pages", "get", MEETINGS.links.oneNoteWebUrl.href]);
back("pages get: the page lookup is not found", "the TypeScript looks in the files of onenote sync", ["pages", "get", "Work/Meetings/Retro"], {
  graph: scene("page-404", [[`${SITE}/onenote/sections/${MEETINGS.id}/pages${filterPage("Retro")}`, graphError(404, "itemNotFound", "Not found")]]),
  again: true,
});

// ── what yargs answers ───────────────────────────────────────────────────────

// The command line itself, in every command and language, is compared by a
// test (rs/src/args.rs) and by `rs/help.gen.mjs --check`; here is what the
// two sides print, and where.
add("usage: --help", ["--help"], { sign: "" });
for (const words of ["notebooks", "pages", "read", "export", "pages create", "pages update", "cp", "sync", "auth logout", "search", "upgrade"]) add(`usage: ${words} --help`, [...words.split(" "), "--help"], { sign: "" });
add("usage: -h before the command", ["-h", "pages", "rename"], { sign: "" });
add("usage: help as the last word", ["pages", "append", "help"], { sign: "" });
add("usage: help wins over the version", ["read", "-v", "-h"], { sign: "" });
add("usage: --version", ["--version"], { sign: "" });
add("usage: --version of a global install", ["--version"], { sign: "", env: { ONENOTE_CLI_PACKAGE_ROOT: "<HOME>/global/node_modules/onenote-cli" }, setup: ['sh "<REPO>/rs/parity/global.sh"'], skip: { win32: "Git Bash's ln -s copies the directories" } });
add("usage: -v after a command", ["pages", "get", "x", "-v"], { sign: "" });
const LOCALES = "be cs de en es fi fr he hi hu id it ja ko nb nl nn pirate pl pt pt_BR ru th tr uk_UA uz zh_CN zh_TW".split(" ");
for (const [i, locale] of LOCALES.entries()) {
  const env = { [["LC_ALL", "LC_MESSAGES", "LANG", "LANGUAGE"][i % 4]]: i % 3 ? `${locale}.UTF-8` : locale };
  add(`usage: pages update --help in ${locale}`, ["pages", "update", "--help"], { sign: "", env });
  add(`usage: a missing argument in ${locale}`, ["cp", "x"], { sign: "", env });
  if (!["ja", "ru", "pirate", "pt_BR", "zh_TW"].includes(locale)) continue;
  add(`usage: a missing option in ${locale}`, ["pages", "create", "-t", "x"], { sign: "", env });
  add(`usage: a wrong choice in ${locale}`, ["export", "a", "b", "--format", "$1 {name} \"pdf\""], { sign: "", env });
  add(`usage: words too many in ${locale}`, ["read", "a", "b", " ", "--foo-bar"], { sign: "", env });
}
add("usage: a language yargs does not have", ["cp"], { sign: "", env: { LANG: "sv_SE.UTF-8" } });
add("usage: LC_ALL comes before LANG", ["cp"], { sign: "", env: { LANG: "de_DE.UTF-8", LC_ALL: "fr_FR.UTF-8" } });
add("usage: an empty LC_ALL is passed over", ["cp"], { sign: "", env: { LANG: "de_DE.UTF-8", LC_ALL: "" } });
back("usage: a language with a slash in it", "the name becomes part of a file's name", ["cp"], { sign: "", env: { LC_ALL: "x/de" } });
back("usage: YARGS_DISABLE_WRAP", "yargs then does not wrap its help", ["cp", "--help"], { sign: "", env: { YARGS_DISABLE_WRAP: "1" } });
back("usage: FORCE_COLOR=1", "bun colours an error by it", ["cp"], { sign: "", env: { FORCE_COLOR: "1" } });
back("usage: --no-md", YARGS, ["pages", "create", "--no-md"], { sign: "" });
back("usage: -abc", YARGS, ["read", "-abc"], { sign: "" });
back("usage: -- before a name that starts with a dash", YARGS, ["pages", "get", "--", "-x"], { sign: "" });
add("usage: --position without insert", ["pages", "update", "x", "-t", "body", "-a", "append", "-c", "y", "-p", "after"], { sign: "" });
add("usage: insert without --position", ["pages", "update", "x", "-t", "#a", "--action=insert", "-c", "y"], { sign: "" });
add("usage: --md for a title", ["pages", "update", "x", "-t", "title", "-a", "replace", "-c", "y", "--md"], { sign: "" });
add("usage: an option of another command", ["sections", "list", "--section", "A"], { sign: "" });
add("usage: no command", [], { sign: "" });
add("usage: an unknown command", ["frobnicate", "x"], { sign: "" });
add("usage: a group without its command", ["notebooks"], { sign: "" });
add("usage: a .env here that is of no concern", ["cp"], { sign: "", files: { ".env": "FOO=bar\n" } });
back("usage: a .env here that sets LANG", "bun loads it, and yargs reads LANG", ["cp"], { sign: "", files: { ".env": "LANG=de\n" } });

// ── read, pages content, export ──────────────────────────────────────────────

const RES = (n, kind = "$value") => `https://graph.microsoft.com/v1.0/users('alice@contoso.example')/onenote/resources/1-${hex(n, 32)}!1-${SECTION_GUID}/${kind}`;
const resourceRoute = (n) => RES(n, "content").replace("https://graph.microsoft.com/v1.0", "");
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
const media = (type, base64, status) => ({ ...(status ? { status } : {}), headers: type ? { "content-type": type } : {}, base64 });
const MEDIA = [
  [resourceRoute(0x701), media("image/png", PNG)],
  [resourceRoute(0x702), media("application/octet-stream", Buffer.from("%PDF-1.4 not really").toString("base64"))],
  [resourceRoute(0x703), graphError(404, "itemNotFound", "Gone")],
  [resourceRoute(0x704), [{ status: 503, headers: { "retry-after": "1" }, body: "busy" }, media("image/svg+xml; charset=utf-8", Buffer.from("<svg/>").toString("base64"))]],
  [resourceRoute(0x705), media("", Buffer.from("plain bytes").toString("base64"))],
];
const internal = (title, { base = `${DOCS}/Old/Work`, page = guid(0x401) } = {}) => `onenote:Meetings.one#${encodeURIComponent(title)}&amp;section-id={${SECTION_GUID.toUpperCase()}}&amp;page-id={${page.toUpperCase()}}&amp;end&amp;base-path=${base}`;
const RICH = `<html lang="en-US">\n\t<head>\n\t\t<title>Retro</title>\n\t\t<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />\n\t\t<style>p { color: red }</style>\n\t</head>\n\t<body data-absolute-enabled="true" style="font-family:Calibri;font-size:11pt">\n\t\t<div style="position:absolute;left:48px;top:115px;width:624px">\n\t\t\t<p style="margin-top:0pt">First &amp; second &lt;line&gt;<br />after&nbsp;a break &quot;q&quot; &#39;s&#39; &amp;lt;</p>\n\t\t\t<p>was <span style="text-decoration:line-through">wrong</span>, <del>gone</del> and <s>struck</s></p>\n\t\t\t<h1>Head \u00fcber \u{1f600}</h1>\n\t\t\t<ul>\n\t\t\t\t<li>one</li>\n\t\t\t\t<li><p data-tag="to-do">two</p></li>\n\t\t\t</ul>\n\t\t\t<ol><li>first</li></ol>\n\t\t\t<table style="border:1px solid"><tr><td><p>a|b</p></td><td><b>c</b><br/>d</td><td></td></tr><tr><td>e</td><td><table><tr><td>in 1</td><td>in 2</td></tr><tr><td>in | 3</td></tr></table> after</td></tr></table>\n\t\t\t<TABLE><tr><th>H1</th><th> </th></tr><tr><td>v</td><td><a href="https://h.example/x">cell link</a></td></tr></TABLE>\n\t\t\t<table></table>\n\t\t\t<p>see <a href="https://h.example/a?b=1&amp;c=(2)">web [link]</a>, <a href="${internal("Weekly sync", { page: guid(0x402) })}">page <b>link</b></a>, <a href="mailto:x@h.example">mail</a>, <a name="x">no link</a> and <a href='https://h.example/plain'></a></p>\n\t\t\t<img alt="A [chart]" data-fullres-src="${RES(0x701)}" data-fullres-src-type="image/png" src="${RES(0x799)}" data-src-type="image/jpeg" width="5" />\n\t\t\t<object data-attachment="notes \\ [1].pdf" type="application/pdf" data="${RES(0x702)}" />\n\t\t\t<p><img src="https://h.example/elsewhere.png" /><img alt="nothing" /></p>\n\t\t</div>\n\t</body>\n</html>\n`;
const ODD_MEDIA = `<p>${[0x701, 0x702, 0x703, 0x704, 0x705].map((n) => `<img src="${RES(n)}" alt=" m${hex(n, 1)} ">`).join("\n")}</p><object data='${RES(0x701, "content")}' type="image/svg+xml"></object><img src="${RES(0x701)}">`;
const content = (html) => ({ headers: { "content-type": "text/html; charset=utf-8" }, body: html });
const contentRoute = (n) => `${SITE}/onenote/pages/${n.id}/content`;
const READS = [
  [contentRoute(RETRO), content(RICH)],
  [`/me/onenote/pages/${RETRO.id}/content`, content(RICH)],
  [contentRoute(WEEKLY), content("<html><head><title>Weekly sync</title></head><body><p>Hello</p></body></html>")],
  [contentRoute(PLAN), content(ODD_MEDIA)],
  ...MEDIA,
  [`${SITE}/onenote/sections/${MEETINGS.id}/pages?$select=id,title&$top=100`, ok({ value: [...PAGES, { id: "x" }, { title: null }, { title: 5 }] })],
  [`${SITE}/onenote/sections/${QA.id}/pages?$select=id,title&$top=100`, ok({ value: [] })],
];
scene("reads", READS);
const ASSETS = ["<ROOT>/home/pkg/.onenote/assets"];
const NO_MEDIA_ON_WINDOWS = { win32: "media are left to the JavaScript there: Windows' paths have rules of their own" };
const read = (name, args, options = {}) => add(name, args, { graph: "reads", ...options });
/** A read that downloads media, which on Windows goes back after asking Graph. */
const reads = (name, args, options = {}) => read(name, args, { handback: NO_MEDIA_ON_WINDOWS, again: true, shows: ASSETS, ...options });
reads("read: a page with everything", ["read", "Work/Meetings/Retro"]);
reads("read: a page by its Graph ID", ["read", RETRO.id]);
reads("read: a page by its address", ["read", RETRO.links.oneNoteWebUrl.href]);
reads("read: media of every kind, one gone, one busy at first", ["read", "Work/Meetings/Plan (v2)"]);
reads("read: media that are there already", ["read", "Work/Meetings/Retro"], {
  setup: [`mkdir -p ${ROOT}/.onenote/assets && node -e 'const { createHash } = require("crypto"); const url = process.argv[1].replace("$value", "content"); const hash = createHash("sha1").update(url).digest("hex").slice(0, 10); const id = url.split("/").at(-2); require("fs").writeFileSync(process.argv[2] + "/" + (id + "-" + hash).replace(/[^a-zA-Z0-9._-]+/g, "-") + ".png", "mine")' '${RES(0x701)}' ${ROOT}/.onenote/assets`],
});
reads("read: ONENOTE_READ_ASSET_DIR below here", ["read", "Work/Meetings/Retro"], { env: { ONENOTE_READ_ASSET_DIR: "media/./x" }, shows: ["<CWD>"] });
read("read --html", ["read", "Work/Meetings/Retro", "--html"]);
read("read --html: a page by its address", ["read", "--html", RETRO.links.oneNoteWebUrl.href]);
read("read: a small page", ["read", "Work/Meetings/Weekly sync"], { graph: scene("weekly", [...READS, [`${SITE}/onenote/sections/${MEETINGS.id}/pages${filterPage("Weekly sync")}`, ok({ value: [WEEKLY] })]]) });
read("read: a section", ["read", "Work/Meetings"]);
read("read --html: a section", ["read", "Work/Meetings", "--html"]);
read("read: a section without pages", ["read", "Work/Q&A 'Ideas' list"]);
read("read: a notebook", ["read", "Work"]);
read("read: a notebook by its address", ["read", WORK.links.oneNoteWebUrl.href]);
read("read: a section by its address", ["read", MEETINGS.links.oneNoteWebUrl.href]);
read("read: a media file by its address", ["read", RES(0x702)], { handback: NO_MEDIA_ON_WINDOWS, shows: ASSETS });
read("read: a media file that is gone", ["read", RES(0x703)], { handback: NO_MEDIA_ON_WINDOWS });
read("read: no such page", ["read", "Work/Meetings/Nope"]);
read("read: an address of nothing", ["read", "https://h.example/x"]);
read("read: an ID that is no page", ["read", "1-0123456789abcdef"]);
read("read: an empty page", ["read", "Work/Meetings/Retro"], { graph: scene("empty-page", [...READS, [contentRoute(RETRO), content("")]]) });
read("read --html: an empty page", ["read", "Work/Meetings/Retro", "--html"], { graph: "empty-page" });
read("read: 403 for the page", ["read", "Work/Meetings/Retro"], { graph: scene("page-403", [...READS, [contentRoute(RETRO), graphError(403, "40003", "No access")]]) });
read("read: 429, then the page", ["read", "Work/Meetings/Weekly sync"], {
  graph: scene("page-429", [...READS, [`${SITE}/onenote/sections/${MEETINGS.id}/pages${filterPage("Weekly sync")}`, ok({ value: [WEEKLY] })], [contentRoute(WEEKLY), [{ status: 429, headers: { "retry-after": "1" }, body: "" }, content("<p>at last</p>")]]]),
});
read("read: a letter that is longer when small", ["read", "Work/Meetings/Retro"], {
  graph: scene("dotted-i", [...READS, [contentRoute(RETRO), content("<p>\u0130</p><table><tr><td>x</td></tr></table>")]]),
  again: true,
});
read("read: a link that cannot be decoded", ["read", "Work/Meetings/Retro"], { graph: scene("bad-link", [...READS, [contentRoute(RETRO), content('<a href="onenote:100%.one#x&base-path=https://h.example/n">x</a>')]]), again: true });
// Addresses of Doc.aspx with the Graph ids in them.
const DOC = (query) => `https://${HOST}/personal/alice_contoso_example/_layouts/15/Doc.aspx?sourcedoc=%7B${guid(0x501)}%7D&file=Meetings.one&${query}`;
const FILE_ID = `wdsectionfileid=%7B${SECTION_GUID.toUpperCase()}%7D`;
const DOC_PAGE = DOC(`wdpartid=%7B${guid(0x401).toUpperCase()}%7D%7B7%7D&${FILE_ID}`);
const DOC_PAGE_ID = `1-${guid(0x401).replace(/-/g, "")}!7-${SECTION_GUID}`;
const BY_ID = [
  ...READS,
  [`${SITE}/onenote/pages/${DOC_PAGE_ID}/content`, content("<p>by id</p>")],
  [`${SITE}/onenote/pages/${DOC_PAGE_ID}?$select=id,title,links`, ok({ id: DOC_PAGE_ID, title: "By ID", links: RETRO.links })],
  [`${SITE}/onenote/sections/1-${SECTION_GUID}?$select=displayName`, ok({ displayName: "Meetings" })],
  [`${SITE}/onenote/sections/1-${SECTION_GUID}/pages?$select=id,title&$top=100`, ok({ value: [RETRO, WEEKLY] })],
  [`${SITE}/onenote/sections/1-${SECTION_GUID}/pages?$select=id,title,links&$top=100&$orderby=order`, ok({ value: [RETRO] })],
];
scene("by-id", BY_ID);
read("read: an address with the page's Graph ID", ["read", DOC_PAGE], { graph: "by-id" });
read("read: an address with the page's Graph ID, without its title", ["read", DOC_PAGE], { graph: scene("by-id-untitled", [...BY_ID, [`${SITE}/onenote/pages/${DOC_PAGE_ID}?$select=id,title,links`, graphError(500, "x", "no")]]) });
read("read: an address with the section's Graph ID", ["read", DOC(FILE_ID)], { graph: "by-id" });
read("read: an address with a Graph ID that is not found, then by name", ["read", DOC(FILE_ID)], { graph: "reads" });
// Sections of OneDrive for consumers.
const LIVE = `https://onedrive.live.com/edit.aspx?resid=1&sourcedoc=%7B${SECTION_GUID}%7D&file=Meetings.one`;
const LIVE_PAGE = `${LIVE}&wd=target%28Meetings.one%7C${SECTION_GUID}%2FRetro%7C${guid(0x401)}%2F%29`;
scene("live", [...READS, [`/me/onenote/sections/0-${SECTION_GUID}/pages?$select=id,title,links&$top=100`, ok({ value: [WEEKLY, RETRO] })], [`/me/onenote/sections/0-${SECTION_GUID}?$select=displayName`, ok({ displayName: "Meetings" })], [`/me/onenote/pages/${RETRO.id}/content`, content("<p>live</p>")]]);
read("read: a section on OneDrive", ["read", LIVE], { graph: "live" });
read("read: a page on OneDrive", ["read", LIVE_PAGE], { graph: "live" });
read("read: a section on OneDrive that is gone", ["read", LIVE]);
// Links to other pages: from the search index, or by the notebook's name.
const LINKS = `<p>${[internal("In the index"), internal("Elsewhere", { page: guid(0x4ff) }), internal("Unknown (notebook)", { base: "https://h.example/n/Gone", page: guid(0x4fe) }), `onenote:https://h.example/x.one`, `onenote:Meetings.one#&amp;section-id=${SECTION_GUID}&amp;base-path=${DOCS}/Old/Work`].map((href, i) => `<a href="${href}">l${i}</a>`).join(" ")}</p>`;
scene("links", [...READS, [contentRoute(RETRO), content(LINKS)]]);
const INDEX = [{ page_guid: guid(0x401), notebook: "Work", section: "Meetings", title: "In the index", body: "x", web_url: "https://h.example/current?wd=(1)" }];
write(path.join(GRAPH_DIR, "index.json"), INDEX);
read("read: links to other pages", ["read", "Work/Meetings/Retro"], { graph: "links" });
read("read: links to pages in the search index", ["read", "Work/Meetings/Retro"], {
  graph: "links",
  setup: [`bun "<REPO>/rs/parity/make-db.ts" "<REPO>/rs/parity/graph/index.json" --wal empty`],
  handback: { win32: "SQLite is not compiled in there" },
  again: true,
});
read("pages content", ["pages", "content", "Work/Meetings/Retro"]);
read("pages content: an ID", ["pages", "content", RETRO.id]);
read("pages content: no such page", ["pages", "content", "Work/Meetings/Nope"]);
read("pages content: in quotes after =", ["sections", "list", "--notebook='Work'"]);
read("pages content: two pairs of quotes after =", ["sections", "list", "--notebook=\"'Work'\""]);

const ON_WINDOWS = { win32: "export is left to the JavaScript there: Windows' paths have rules of their own" };
/** Media are downloaded side by side, so the requests are compared as a set. */
const exports_ = (name, args, options = {}) => read(name, ["export", ...args], { handback: ON_WINDOWS, again: true, shows: ["<CWD>"], ...options });
exports_("export: a page to a .md file", ["Work/Meetings/Retro", "out/retro.md"]);
exports_("export: a page to a .html file", ["Work/Meetings/Retro", "retro.HTML"]);
exports_("export: a page to a directory", ["Work/Meetings/Plan (v2)", "./out/../here"]);
exports_("export: a page as HTML to a directory", [RETRO.id, "d", "--format", "html"]);
exports_("export: --format before the file's ending, and --assets-dir", ["Work/Meetings/Retro", "x.html", "--format=md", "--assets-dir", "../cwd/m"]);
exports_("export: a page by its address", [DOC_PAGE, "x.md"], { graph: "by-id" });
exports_("export: a page by its address, whose title is not to be had", [DOC_PAGE, "x"], { graph: "by-id-untitled" });
exports_("export: a section by its address", [DOC(FILE_ID), "s"], { graph: scene("by-id-export", [...BY_ID, [contentRoute(RETRO), content("<p>r</p>")]]) });
const listing = (id) => `${SITE}/onenote/sections/${id}/pages?$select=id,title,links&$top=100&$orderby=order`;
const MORE = `${SITE}/onenote/sections/${MEETINGS.id}/pages?$select=id,title,links&$top=100&$orderby=order&$skip=1`;
exports_("export: a section, its pages on two answers", ["Work/Meetings", "s"], {
  graph: scene("two-answers", [...READS, [listing(MEETINGS.id), ok({ value: [WEEKLY], "@odata.nextLink": `https://graph.microsoft.com/v1.0${MORE}` })], [MORE, ok({ value: [] })]]),
});
const TITLES = ["a/b: c?", "A-B- C-", "..", "CON", "tab\there"].map((title, i) => ({ ...page(0x410 + i, title) }));
exports_("export: a section, titles that are no file names", ["Work/Meetings", "s", "--format", "html"], {
  // The TypeScript writes the pages as they come: here one after another.
  graph: scene("odd-titles", [...READS, [listing(MEETINGS.id), ok({ value: TITLES })], ...TITLES.map((p, i) => [contentRoute(p), { ...content(`<html><HEAD lang="x"></HEAD><p>${i}</p></html>`), delay: 500 * i }])]),
});
exports_("export: a section without pages", ["Work/Q&A 'Ideas' list", "s"], { graph: scene("no-pages", [...READS, [listing(QA.id), ok({ value: [] })]]) });
// A page that fails: the ones before it are there, those after it are not
// asked for any more, and the export does not begin again.
const later = (reply, ms) => ({ ...reply, delay: ms });
const text = (words) => content(`<html><head><title>x</title></head><body><p>${words}</p></body></html>`);
exports_("export: a section, one page of which fails", ["Work/Meetings", "s"], {
  graph: scene("page-fails", [...READS, [listing(MEETINGS.id), ok({ value: [RETRO, WEEKLY] })], [contentRoute(RETRO), text("first")], [contentRoute(WEEKLY), later(graphError(500, "x", "no"), 900)]]),
});
exports_("export: a section, a page of which is dropped", ["Work/Meetings", "s"], {
  graph: scene("page-dropped", [...READS, [listing(MEETINGS.id), ok({ value: [RETRO, WEEKLY] })], [contentRoute(RETRO), text("first")], [contentRoute(WEEKLY), { drop: true, delay: 900 }]]),
});
exports_("export: a section, a page of which is busy at first", ["Work/Meetings", "s"], {
  graph: scene("page-busy", [...READS, [listing(MEETINGS.id), ok({ value: [WEEKLY] })], [contentRoute(WEEKLY), [{ status: 429, headers: { "retry-after": "1" }, body: "" }, text("then")]]]),
});
exports_("export: a section that is not listed", ["Work/Meetings", "s"], { graph: scene("section-not-listed", [...READS, [listing(MEETINGS.id), graphError(403, "x", "no")]]) });
exports_("export: a section, an image of which is dropped", ["Work/Meetings", "s"], {
  graph: scene("image-dropped", [...READS, [listing(MEETINGS.id), ok({ value: [PLAN] })], [contentRoute(PLAN), text(`<img src="${RES(0x711)}"> <img src="${RES(0x701)}">`)], [resourceRoute(0x711), { drop: true }]]),
});
exports_("export: a section, a file where its directory should be", ["Work/Meetings", "s"], { files: { s: "a file" }, graph: scene("file-in-the-way", [...READS, [listing(MEETINGS.id), ok({ value: [WEEKLY] })]]) });
exports_("export: a page with a link that cannot be decoded", ["Work/Meetings", "s"], {
  graph: scene("export-bad-link", [...READS, [listing(MEETINGS.id), ok({ value: [WEEKLY] })], [contentRoute(WEEKLY), text('<a href="onenote:100%.one#x&base-path=https://h.example/n">x</a>')]]),
});

const inside = (kind, id, what) => `${SITE}/onenote/${kind}/${id}/${what}?$select=id,displayName&$top=100`;
const named = (n, displayName) => ({ id: `1-${guid(n)}`, displayName });
const [INNER, DEEPER, SAME] = [named(0x2b1, "Old stuff"), named(0x2b2, "2019: a/b"), named(0x2b3, "meetings")];
const [IN_GROUP, NAMELESS] = [named(0x211, "Notes"), { id: `1-${guid(0x212)}`, displayName: null }];
const NOTEBOOK = [
  ...READS,
  [inside("notebooks", WORK.id, "sections"), [ok({ value: [MEETINGS, QA].map(({ id, displayName }) => ({ id, displayName })), "@odata.nextLink": `https://graph.microsoft.com/v1.0${inside("notebooks", WORK.id, "sections")}&$skip=2` })]],
  [`${inside("notebooks", WORK.id, "sections")}&$skip=2`, ok({ value: [NAMELESS] })],
  // A group of the same name as a section, but for its case.
  [inside("notebooks", WORK.id, "sectionGroups"), ok({ value: [SAME, INNER] })],
  [inside("sectionGroups", SAME.id, "sections"), ok({ value: [] })],
  [inside("sectionGroups", SAME.id, "sectionGroups"), ok({})],
  [inside("sectionGroups", INNER.id, "sections"), ok({ value: [IN_GROUP] })],
  [inside("sectionGroups", INNER.id, "sectionGroups"), ok({ value: [DEEPER] })],
  [inside("sectionGroups", DEEPER.id, "sections"), ok({ value: [IN_GROUP] })],
  [inside("sectionGroups", DEEPER.id, "sectionGroups"), ok({ value: [] })],
  [listing(MEETINGS.id), ok({ value: [WEEKLY, RETRO] })],
  // One after the other: the TypeScript writes them as they come.
  [contentRoute(RETRO), later(content(RICH), 700)],
  [listing(QA.id), ok({ value: [] })],
  [listing(NAMELESS.id), ok({ value: [WEEKLY] })],
  [listing(IN_GROUP.id), ok({ value: [PLAN] })],
];
exports_("export: a notebook", ["Work", "n"], { graph: scene("notebook-export", NOTEBOOK) });
exports_("export: a notebook as HTML, its media in one directory", ["Work", "n", "--format", "html", "--assets-dir", "media"], { graph: "notebook-export" });
exports_("export: a notebook, and [date]", ["Work", "[date]"], { graph: "notebook-export", shows: [], normalize: [["\\d{4}-\\d\\d-\\d\\d(?=[/\\n])", "<TODAY>"]] });
exports_("export: a notebook by its address", [`${DOCS}/Notebooks/Work`, "n"], { graph: "notebook-export" });
exports_("export: a notebook, a page of which fails", ["Work", "n"], { graph: scene("notebook-page-fails", [...NOTEBOOK, [contentRoute(PLAN), graphError(500, "x", "no")]]) });
exports_("export: a notebook, a group of which is not listed", ["Work", "n"], { graph: scene("group-not-listed", [...NOTEBOOK, [inside("sectionGroups", INNER.id, "sections"), graphError(404, "x", "gone")]]) });
exports_("export: a notebook that is not listed", ["Work", "n"], { graph: scene("notebook-not-listed", [...NOTEBOOK, [inside("notebooks", WORK.id, "sections"), graphError(403, "x", "not yours")]]) });
exports_("export: no such notebook", ["Nope", "n"]);
exports_("export: an empty notebook", ["Work", "n"], { graph: scene("notebook-empty", [...READS, [inside("notebooks", WORK.id, "sections"), ok({ value: [] })], [inside("notebooks", WORK.id, "sectionGroups"), ok({ value: [] })]]) });

// A library with more than Graph lists: from its folder in OneDrive.
const TOO_MANY = graphError(403, "x", "The number of maximum sections is exceeded. One or more of the document libraries on the user or group's OneDrive contains more than 5,000 OneNote items (notebooks, sections, section groups).");
const folder = (steps) => `/me/drive/root:/${steps.split("/").map(encodeURIComponent).join("/")}:/children?$select=name,file,folder,webUrl&$top=200`;
const oneFile = (name, id) => ({ name, file: {}, webUrl: `https://${HOST}/personal/alice_contoso_example/_layouts/15/Doc.aspx?sourcedoc=%7B${id.toUpperCase()}%7D&file=${encodeURIComponent(name)}` });
const byGuid = (id) => `/me/onenote/sections/0-${id}/pages?$select=id,title,links&$top=100`;
const mine = (n) => `/me/onenote/pages/${n.id}/content`;
const LARGE = [
  ...NOTEBOOK,
  [inside("notebooks", WORK.id, "sections"), TOO_MANY],
  [inside("notebooks", WORK.id, "sectionGroups"), TOO_MANY],
  [
    folder("Notebooks/Work"),
    ok({
      value: [
        oneFile("Meetings.one", SECTION_GUID), { name: "Open Notebook.onetoc2", file: {} }, { name: "OneNote_RecycleBin", folder: {} }, { name: "deletePending", folder: {} },
        { name: "no address.one", file: {} }, oneFile("Ideen \u{1f600}.ONE", OTHER_SECTION_GUID), { name: "R&D (old)", folder: { childCount: 1 } }, { name: "MEETINGS", folder: {} },
      ],
    }),
  ],
  [folder("Notebooks/Work/R&D (old)"), ok({ value: [oneFile("a.one", SECTION_GUID)] })],
  [folder("Notebooks/Work/MEETINGS"), ok({ value: [] })],
  [byGuid(SECTION_GUID), ok({ value: [WEEKLY] })],
  [byGuid(OTHER_SECTION_GUID), ok({ value: [] })],
  [mine(WEEKLY), text("by GUID")],
];
exports_("export: a notebook in a library that is too large to list", ["Work", "n"], { graph: scene("too-large", LARGE) });
exports_("export: a notebook in such a library, whose folder is not known", ["Work", "n"], { graph: scene("too-large-no-folder", [...LARGE, [`${SITE}/onenote/notebooks/${WORK.id}`, graphError(500, "x", "no")]]) });
exports_("export: a notebook in such a library, a folder of which fails", ["Work", "n"], { graph: scene("too-large-fails", [...LARGE, [folder("Notebooks/Work/R&D (old)"), graphError(500, "x", "no")]]) });
exports_("export: no such page", ["Work/Meetings/Nope", "x.md"]);
exports_("export: an address of nothing", ["https://h.example/x", "x.md"]);
exports_("export: [date] in the path", ["Work/Meetings/Retro", "[DATE]/x.md"], { normalize: [["\\d{4}-\\d\\d-\\d\\d(?=/)", "<TODAY>"]] });

// ── commands that change something ───────────────────────────────────────────

// Each request arrives once, and none after it but those the TypeScript
// makes: the log is compared line by line. None of these goes back.
const POST = (route) => `POST ${route}`;
const PATCH = (route) => `PATCH ${route}`;
const created = (json) => ({ status: 201, json });
const NB = "/me/onenote/notebooks";
const change = (name, args, entries, options = {}) => add(name, args, { graph: scene(name.replace(/[^a-zA-Z0-9]+/g, "-").replace(/-$/, "").toLowerCase(), [...READS, ...entries]), ...options });
change("notebooks create", ["notebooks", "create", 'New "one" \\ \u00fc\u{1f600}'], [[POST(NB), created({ id: "1-new", displayName: "New" })]]);
change("notebooks create: 409", ["notebooks", "create", "Work"], [[POST(NB), graphError(409, "20117", "An item with this name already exists in this location.")]]);
change("notebooks create: 500 is not asked again", ["notebooks", "create", "x"], [[POST(NB), { status: 500, headers: { "content-type": "text/html" }, body: "<html>\nno</html>" }]]);
change("notebooks create: the 5000-item code does not go back", ["notebooks", "create", "x"], [[POST(NB), graphError(400, "10008", "Too many items.")]]);
change("notebooks create: 503", ["notebooks", "create", "x"], [[POST(NB), { status: 503, headers: { "retry-after": "1" }, body: "" }]]);
change("notebooks create: 429, then created", ["notebooks", "create", "x"], [[POST(NB), [{ status: 429, headers: { "retry-after": "1" }, body: "" }, created({ id: "1-new", displayName: "x" })]]]);
change("notebooks create: 429 six times", ["notebooks", "create", "x"], [[POST(NB), { status: 429, headers: { "retry-after": "1" }, json: { error: { message: "Slow" } } }]]);
change("notebooks create: the connection is dropped", ["notebooks", "create", "x"], [[POST(NB), { drop: true }]]);
change("notebooks create: the answer is cut off", ["notebooks", "create", "x"], [[POST(NB), { ...created({ id: "1-new", displayName: "a longer name than that" }), cut: true }]]);
change("notebooks create: an answer without a body", ["notebooks", "create", "x"], [[POST(NB), { status: 204 }]]);
change("notebooks create: an empty answer", ["notebooks", "create", "x"], [[POST(NB), { status: 201, body: "" }]]);
change("notebooks create: a web page for an answer", ["notebooks", "create", "x"], [[POST(NB), { status: 200, body: "<html></html>" }]]);
change("notebooks create: a word for an answer", ["notebooks", "create", "x"], [[POST(NB), { status: 200, body: "done" }]]);
change("notebooks create: null for an answer", ["notebooks", "create", "x"], [[POST(NB), { status: 200, body: "null" }]]);
for (const [i, body] of ['{"id":"a', '{"id":"a"', '{"id":1,}', "{'id':1}", '["a",]', '{"id":-}', '{"id":"\\x"}', '{"id":1} and'].entries()) {
  change(`notebooks create: an answer that is not quite JSON, ${i + 1}`, ["notebooks", "create", "x"], [[POST(NB), { status: 201, body }]]);
}
change("notebooks create: minus zero in the answer", ["notebooks", "create", "x"], [[POST(NB), { status: 201, body: '{"id":-0,"displayName":"x"}' }]]);
// Redirects are followed as fetch does, to addresses of Graph's own.
const redirect = (status, location) => ({ status, headers: { location: `/v1.0${location}` } });
change("notebooks create: a 307 is followed", ["notebooks", "create", "x"], [[POST(NB), redirect(307, "/moved?a=b c")], [POST("/moved?a=b c"), created({ id: "1-new", displayName: "x" })]]);
change("notebooks create: a 302 is followed with a GET", ["notebooks", "create", "x"], [[POST(NB), redirect(302, "/moved")], ["/moved", ok({ id: "1-new", displayName: "x" })]]);
change("notebooks create: a 307 that leads round in a circle", ["notebooks", "create", "x"], [[POST(NB), redirect(307, NB)]]);
change("notebooks create: a 307 that does not say where to", ["notebooks", "create", "x"], [[POST(NB), { status: 307, body: "no" }]]);
change("notebooks create: a 304", ["notebooks", "create", "x"], [[POST(NB), { status: 304 }]]);
change("notebooks create: values that are no text", ["notebooks", "create", "x"], [[POST(NB), created({ id: 12.5, displayName: null })]]);
change("notebooks create: nothing in the answer", ["notebooks", "create", "x"], [[POST(NB), created({ id: true })]]);
change("notebooks create: half a character in the answer", ["notebooks", "create", "x"], [[POST(NB), { status: 201, body: '{"id":"a\\ud83d","displayName":"b"}' }]]);
change("notebooks create: an error of another shape", ["notebooks", "create", "x"], [[POST(NB), { status: 400, json: { error: { message: ["a", { b: 1 }] } } }]]);
change("notebooks create: in Japanese, 403", ["notebooks", "create", "x"], [[POST(NB), graphError(403, "x", "no")]], { env: { LANG: "ja_JP.UTF-8" } });
back("notebooks create: a language that is not read here", "whether an error can be printed is settled first", ["notebooks", "create", "x"], { graph: "notebooks-create", env: { LC_ALL: "x/y" } });
back("notebooks create: FORCE_COLOR=0", "whether an error can be printed is settled first", ["notebooks", "create", "x"], { graph: "notebooks-create", env: { FORCE_COLOR: "0" } });
add("notebooks create: without a client id", ["notebooks", "create", "x"], { sign: "config-placeholder", handback: PLACEHOLDER_ON_WINDOWS });
const DRIVE_ITEM = `${SITE}/drive/items/01ABC`;
const driveFolder = (name) => `${SITE}/drive/root:/Notebooks/${encodeURIComponent(name)}:`;
change("notebooks rename: on SharePoint, its folder", ["notebooks", "rename", "Work", "Work 2"], [[driveFolder("Work"), ok({ id: "01ABC" })], [PATCH(DRIVE_ITEM), ok({ id: "01ABC", name: "ignored" })]]);
change("notebooks rename: a folder that is not there", ["notebooks", "rename", "Team Notes", "x"], [[driveFolder("Team Notes"), graphError(404, "itemNotFound", "Not here")]]);
change("notebooks rename: a folder without an ID", ["notebooks", "rename", "Work", "x"], [[driveFolder("Work"), ok({ id: "" })]]);
change("notebooks rename: 423", ["notebooks", "rename", "Work", "x"], [[driveFolder("Work"), ok({ id: "01ABC" })], [PATCH(DRIVE_ITEM), graphError(423, "resourceLocked", "Locked")]]);
change("notebooks rename: an ID", ["notebooks", "rename", SCRATCH.id, "Pad"], [[PATCH(`/me/onenote/notebooks/${SCRATCH.id}`), ok({ displayName: "Pad" })]]);
add("notebooks rename: no such notebook", ["notebooks", "rename", "Nope", "x"], { graph: "reads" });
change("sections create", ["sections", "create", "-n", "Work", "--name", "New"], [[POST(`${SITE}/onenote/notebooks/${WORK.id}/sections`), created({ id: "1-s", displayName: "New" })]]);
change("sections create: a notebook's ID, quoted after =", ["sections", "create", `--notebook="${SCRATCH.id}"`, "--name='a b'"], [[POST(`/me/onenote/notebooks/${SCRATCH.id}/sections`), created({ id: "1-s", displayName: "a b" })]]);
add("sections create: no such notebook", ["sections", "create", "-n", "Nope", "--name", "x"], { graph: "reads" });
change("sections rename", ["sections", "rename", "Work/Meetings", "Talks"], [[PATCH(`${SITE}/onenote/sections/${MEETINGS.id}`), ok({ displayName: "Talks" })]]);
change("sections rename: null for an answer", ["sections", "rename", MEETINGS.id, "Talks"], [[PATCH(`/me/onenote/sections/${MEETINGS.id}`), { body: "null" }]]);
const PAGES_OF_MEETINGS = `${SITE}/onenote/sections/${MEETINGS.id}/pages`;
const MADE = [[POST(PAGES_OF_MEETINGS), created({ id: "1-p", title: "T" })]];
change("pages create", ["pages", "create", "-s", "Work/Meetings", "-t", "T & <b>", "-b", "<p>x</p>\n<p>\u00fc</p>"], MADE);
add("pages create: without a body", ["pages", "create", "--section", "Work/Meetings", "--title", "T"], { graph: "pages-create" });
add("pages create: a body of blanks", ["pages", "create", "--section", "Work/Meetings", "--title", "T", "--body", " \n ", "--md"], { graph: "pages-create" });
const NOTES_MD = "# Title *a*\r\n\r\npara `co<de>` **b** __c__ *d* _e_ [l](https://h.example/?a=1&b=2)\nnext | line\n\n- one\n* two `x`\n+ three\n1. first\n2. second\n\n> quote *q*\n>none\n***\n- - -\n```ts-x\nconst a = \"<b>\";\n\n  x\n```\n####### seven\n###### six\n```\nopen `end`\n  tail";
add("pages create: --md", ["pages", "create", "--section", "Work/Meetings", "--title", "T", "--md", "--body", NOTES_MD], { graph: "pages-create" });
for (const [i, md] of ["a*b*c *d*e* f* _g_h_ (_i_) **j*k** `l``m`", "\u{1f600}*x*\u{1f600} \u00e4_y_ \u00e4*z*\u00e4 [a](b) [c](https://d e) [\u00fc](http://\u00fc)", "```\nx\n```y\n```\nz\n```", "1) no\n-no\n--- -\n#no\n# \u00a0yes\u2028no\n\u00a0- nbsp", "\\*a\\* & &amp;", "***a*** ___b___ ****", "- a\n\n- b\n1. c\ntext\n- d"].entries()) {
  add(`pages create: --md, text ${i + 1}`, ["pages", "create", "--section", "Work/Meetings", "--title", "T", "--md", `--body=${md}`], { graph: "pages-create" });
}
add("pages create: a notebook is no section", ["pages", "create", "-s", "Work", "-t", "T"], { graph: "reads" });
const CONTENT_OF_RETRO = PATCH(contentRoute(RETRO));
const DONE = [[CONTENT_OF_RETRO, { status: 204 }]];
change("pages append", ["pages", "append", "Work/Meetings/Retro", "-c", "<p>\"more\"</p>"], DONE);
add("pages append: --md", ["pages", "append", "Work/Meetings/Retro", "--md", "--content=- a\n- b"], { graph: "pages-append" });
back("pages append: a text that starts with a dash", "yargs takes it for an option, and appends nothing", ["pages", "append", "Work/Meetings/Retro", "--md", "-c", "- a\n- b"], { graph: "pages-append" });
add("pages append: nothing", ["pages", "append", "Work/Meetings/Retro", "-c", ""], { graph: "pages-append" });
change("pages append: 400", ["pages", "append", "Work/Meetings/Retro", "-c", "x"], [[CONTENT_OF_RETRO, graphError(400, "20135", "Bad \u201cHTML\u201d")]]);
change("pages append: the connection is dropped", ["pages", "append", "Work/Meetings/Retro", "-c", "x"], [[CONTENT_OF_RETRO, { drop: true }]]);
change("pages append: a 302 is followed with the same PATCH", ["pages", "append", "Work/Meetings/Retro", "-c", "x"], [[CONTENT_OF_RETRO, redirect(302, "/moved")], [PATCH("/moved"), { status: 204 }]]);
change("pages append: a 303 is followed with a GET", ["pages", "append", "Work/Meetings/Retro", "-c", "x"], [[CONTENT_OF_RETRO, redirect(303, "/moved")], ["/moved", ok({})]]);
change("pages append: an ID", ["pages", "append", RETRO.id, "-c", "x"], [[PATCH(`/me/onenote/pages/${RETRO.id}/content`), { status: 204 }]]);
add("pages rename", ["pages", "rename", "Work/Meetings/Retro", "New %s \"title\""], { graph: "pages-append" });
add("pages rename: by the page's address", ["pages", "rename", RETRO.links.oneNoteWebUrl.href, "x"], { graph: "pages-append" });
add("pages update: append to an element", ["pages", "update", "Work/Meetings/Retro", "-t", "#p:{1}", "-a", "append", "-c", "x"], { graph: "pages-append" });
add("pages update: insert before", ["pages", "update", "Work/Meetings/Retro", "--target=#p", "--action=insert", "--position=before", "--content=**x**", "--md"], { graph: "pages-append" });
const { createHash } = await import("node:crypto");
const SHA = createHash("sha256").update(RICH).digest("hex").slice(0, 4);
const replace = (...more) => ["pages", "update", "Work/Meetings/Retro", "-t", "body", "-a", "replace", "-c", "x", ...more];
add("pages update: replace without --sha is a dry run", replace(), { graph: "pages-append" });
add("pages update: replace with the page's sha", replace("--sha", SHA), { graph: "pages-append" });
add("pages update: replace with another sha", replace("--sha", "0000"), { graph: "pages-append" });
add("pages update: replace with an empty --sha", replace("--sha="), { graph: "pages-append" });
const GONE = [[`DELETE ${SITE}/onenote/pages/${RETRO.id}`, { status: 204 }]];
change("rm: a dry run without --sha", ["rm", "Work/Meetings/Retro"], GONE);
const RM = "rm-a-dry-run-without-sha";
add("rm: with the page's sha", ["rm", "Work/Meetings/Retro", "--sha", SHA], { graph: RM });
add("delete: with another sha", ["delete", "Work/Meetings/Retro", "--sha", "beef"], { graph: RM });
add("pages delete: with the page's sha", ["pages", "delete", "Work/Meetings/Retro", `--sha=${SHA}`], { graph: RM });
add("pages delete: a page by its address", ["pages", "delete", RETRO.links.oneNoteWebUrl.href, "--sha", SHA], { graph: RM });
add("rm: a section is no page", ["rm", "Work/Meetings", "--sha", SHA], { graph: RM });
add("rm: no such page", ["rm", "Work/Meetings/Nope", "--sha", SHA], { graph: RM });
change("rm: 404 for the change", ["rm", "Work/Meetings/Retro", "--sha", SHA], [[`DELETE ${SITE}/onenote/pages/${RETRO.id}`, graphError(404, "20102", "Gone already")]]);
// The one known difference: when a connection that was used before is closed
// without an answer, bun's fetch sends a DELETE a second time by itself (not
// a POST or PATCH). The binary sends every change once (a test in
// rs/src/graph.rs counts them). So here the requests are compared as a set.
change("rm: the connection is dropped (bun sends the DELETE twice, the binary once)", ["rm", "Work/Meetings/Retro", "--sha", SHA], [[`DELETE ${SITE}/onenote/pages/${RETRO.id}`, { drop: true }]], { again: true });
change("rm: a 308 is followed", ["rm", "Work/Meetings/Retro", "--sha", SHA], [[`DELETE ${SITE}/onenote/pages/${RETRO.id}`, redirect(308, "/moved")], ["DELETE /moved", { status: 204 }]]);
change("rm: the page changes between the two looks at it", ["rm", "Work/Meetings/Retro", "--sha", SHA], [...GONE, [contentRoute(RETRO), content(`${RICH} `)]]);
add("rename: a notebook", ["rename", "Work", "Work 2"], { graph: "notebooks-rename-on-sharepoint-its-folder" });
add("rename: a section", ["rename", "Work/Meetings", "Talks"], { graph: "sections-rename" });
add("rename: a page", ["rename", "Work/Meetings/Retro/", "x"], { graph: "pages-append" });
add("rename: an ID", ["rename", "0-1234567890abcdef", "x"], { graph: "reads" });
add("rename: an address", ["rename", "https://h.example/", "x"], { graph: "reads" });
change("rename: a section, null for an answer", ["rename", "Work/Meetings", "x"], [[PATCH(`${SITE}/onenote/sections/${MEETINGS.id}`), { body: "null" }]]);
const COPY = POST(`${SITE}/onenote/sections/${MEETINGS.id}/copyToNotebook`);
const OPERATION = "/me/onenote/operations/copy-1";
const accepted = { status: 202, headers: { "operation-location": `https://graph.microsoft.com/v1.0${OPERATION}` } };
change("cp", ["cp", "Work/Meetings", "Team Notes"], [[COPY, accepted], [OPERATION, [ok({ status: "running" }), ok({ status: "completed", resourceLocation: "https://graph.microsoft.com/v1.0/me/onenote/sections/1-c" })]]]);
change("cp: it fails", ["cp", "Work/Meetings", "Team Notes"], [[COPY, accepted], [OPERATION, ok({ status: "failed", error: { code: "x", message: "No \"room\"" } })]]);
change("cp: completed, and no word of where", ["cp", "Work/Meetings", "Team Notes"], [[COPY, accepted], [OPERATION, ok({ status: "completed" })]]);
change("cp: Graph does not say where to ask", ["cp", "Work/Meetings", "Team Notes"], [[COPY, { status: 202 }]]);
change("cp: the state cannot be read", ["cp", "Work/Meetings", "Team Notes"], [[COPY, accepted], [OPERATION, [{ json: {} }, graphError(500, "x", "Oops")]]]);
// A GET that gets no answer on a connection that was used before is sent
// once more by bun's fetch, on a new one; so does the binary.
const DROP = { drop: true };
const DONE_COPYING = ok({ status: "completed" });
change("cp: the first question for the state is dropped", ["cp", "Work/Meetings", "Team Notes"], [[COPY, accepted], [OPERATION, [DROP, DONE_COPYING]]]);
change("cp: the second question for the state is dropped", ["cp", "Work/Meetings", "Team Notes"], [[COPY, accepted], [OPERATION, [ok({ status: "running" }), DROP, DONE_COPYING]]]);
change("cp: a question for the state is dropped twice", ["cp", "Work/Meetings", "Team Notes"], [[COPY, accepted], [OPERATION, [ok({ status: "running" }), DROP]]]);
change("cp: a question is dropped after an answer that closed the connection", ["cp", "Work/Meetings", "Team Notes"], [[COPY, accepted], [OPERATION, [{ ...ok({ status: "running" }), headers: { connection: "close" } }, DROP, DONE_COPYING]]]);
change("cp: the state is cut off", ["cp", "Work/Meetings", "Team Notes"], [[COPY, accepted], [OPERATION, [ok({ status: "running" }), { ...ok({ status: "completed" }), cut: true }, DONE_COPYING]]]);
change("cp: the state is somewhere else", ["cp", "Work/Meetings", "Team Notes"], [[COPY, accepted], [OPERATION, redirect(302, "/moved")], ["/moved", DONE_COPYING]]);
change("cp: 400", ["cp", "Work/Meetings", "Team Notes"], [[COPY, graphError(400, "x", "Not that one")]]);
add("cp: between two places", ["cp", MEETINGS.id, "Work"], { graph: "reads" });
add("cp: no such notebook", ["cp", "Work/Meetings", "Nope"], { graph: "reads" });

// ── the sign-in ──────────────────────────────────────────────────────────────

// What Microsoft's sign-in service answers, from the same stand-in.
const TOKEN = "POST /login/common/oauth2/v2.0/token";
const DEVICE_CODE = "POST /login/common/oauth2/v2.0/devicecode";
const with_ = (field, value) => `${TOKEN} ${field}=${value}`;
const ALICE_RT = with_("refresh_token", "parity-rt-alice");
const DEVICE = with_("device_code", "parity-dc-1");
const ALL_SCOPES = "Notes.Read Notes.ReadWrite Notes.Read.All Notes.ReadWrite.All Files.Read Files.Read.All Files.ReadWrite Files.ReadWrite.All Sites.Read.All User.Read profile openid email";
const WHO = {
  alice: { oid: "aaaaaaaa-0000-4000-8000-00000000a11c", tid: "cccccccc-0000-4000-8000-00000000c0de", name: "Alice Example", preferred_username: "alice@contoso.example" },
  bob: { oid: "00000000-0000-0000-0b0b-000000000b0b", tid: "9188040d-6c67-4c5b-b112-36a304b66dad", name: "Bob Example", preferred_username: "bob@outlook.example" },
};
const clientInfo = ({ oid, tid }) => Buffer.from(JSON.stringify({ uid: oid, utid: tid })).toString("base64url");
/** Tokens for `who`, numbered; `more` replaces fields (undefined: leaves them out), `claims` those of the ID token. */
const tokensFor = (who, n = 2, more = {}, claims = {}) => ({
  ...(claims ? { claims: { ...WHO[who], sub: `sub-${who}`, ver: "2.0", iat: 1765000000 + n, ...claims } } : {}),
  json: { token_type: "Bearer", scope: ALL_SCOPES, expires_in: 3600, ext_expires_in: 3600, access_token: `parity-at-${who}-${n}`, refresh_token: `parity-rt-${who}-${n}`, client_info: clientInfo(WHO[who]), ...more },
});
const refused = (error, more = {}, status = 400, headers) => ({ status, ...(headers ? { headers } : {}), json: { error, error_description: `AADSTS70008: ${error}, says the stand-in.`, error_codes: [70008], timestamp: "2026-03-08 09:05:07Z", trace_id: "trace", correlation_id: "correlation", ...more } });
const enterCode = { json: { user_code: "PARITY123", device_code: "parity-dc-1", verification_uri: "https://login.example/device", expires_in: 900, interval: 1, message: "To sign in, use a web browser to open the page https://login.example/device and enter the code PARITY123 to authenticate." } };
/**
 * The same without the code apart, so that nothing is copied to the
 * clipboard. On Windows that goes through PowerShell, which takes 12 seconds
 * and more in a case's bare environment: so one case copies, and the others
 * do not. (Nor could a case that ends with an
 * error: the command does not wait for the copy then, and whether it still
 * says "copied" would be a matter of milliseconds.)
 */
const showCode = { json: { ...enterCode.json, user_code: undefined } };
const PENDING = refused("authorization_pending");

/**
 * A case with a sign-in: `answers` are the service's ([key, reply or
 * replies]), beside the scenery `on`. Without one, a refresh is refused and
 * so is a device code.
 */
function signsIn(name, args, answers, { sign = "config,alice-expired", on = "reads", handback, ...options } = {}) {
  const file = `sign-in-${name.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/-$/, "")}`;
  if (SCENES[file]) throw new Error(`two sceneries are called ${file}`);
  SCENES[file] = { ...SCENES[on], ...Object.fromEntries(answers.map(([key, reply]) => [key, [].concat(reply)])) };
  make(main, `sign-in: ${name}`, args, { sign, graph: file, tokens: true, handback, ...options });
}
const LIST = ["notebooks", "list"];
const REFRESHED = [[ALICE_RT, [tokensFor("alice"), refused("invalid_grant")]]];
const again = (n, reply) => [with_("refresh_token", `parity-rt-alice-${n}`), reply];

// The refresh token is traded in, and the cache is the one MSAL writes.
signsIn("an access token that has expired", LIST, REFRESHED);
signsIn("an access token that expires in two minutes", LIST, REFRESHED, { sign: "config,alice-near" });
signsIn("no access token", LIST, REFRESHED, { sign: "config,alice-no-at" });
signsIn("no access token, one page", ["pages", "get", RETRO.id], REFRESHED, { sign: "config,alice-no-at" });
signsIn("an access token without every scope", LIST, REFRESHED, { sign: "config,alice-few-scopes" });
signsIn("an access token from the future", LIST, REFRESHED, { sign: "config,alice-back-in-time" });
signsIn("a good token is left alone", LIST, REFRESHED, { sign: "config,alice" });
signsIn("a second account stays", LIST, REFRESHED, { sign: "config,alice-expired,bob" });
signsIn("the first account is the one", LIST, REFRESHED, { sign: "config,bob,alice-expired" });
signsIn("both have expired", LIST, [...REFRESHED, [with_("refresh_token", "parity-rt-bob"), tokensFor("bob")]], { sign: "config,bob-expired,alice-expired" });
signsIn("tokens of another client stay", LIST, REFRESHED, { sign: "config,alice-other-client,alice-expired" });
signsIn("what MSAL does not know stays", LIST, REFRESHED, { sign: "config,alice-extras,bob" });
signsIn("a cache with line breaks", LIST, REFRESHED, { sign: "config,alice-expired,spaced" });
signsIn("a guest in another tenant", LIST, REFRESHED, { sign: "config,alice-guest" });
signsIn("an account under another name of the service", LIST, REFRESHED, { sign: "config,alice-other-names" });
signsIn("other access tokens, one with a scope in common", LIST, REFRESHED, { sign: "config,alice-other-scopes" });
signsIn("the client id from ONENOTE_CLIENT_ID", LIST, REFRESHED, { sign: "alice-expired", env: { ONENOTE_CLIENT_ID: "11111111-2222-4333-8444-555555555555" } });
signsIn("a cache only its owner can read", LIST, REFRESHED, { setup: ["chmod 600 <HOME>/.onenote-cli/msal-cache.json"] });
signsIn("a cache everyone can write", LIST, REFRESHED, { setup: ["chmod 666 <HOME>/.onenote-cli/msal-cache.json"] });
signsIn("a cache that is a link", LIST, REFRESHED, { setup: ["mkdir <HOME>/elsewhere", "mv <HOME>/.onenote-cli/msal-cache.json <HOME>/elsewhere/tokens", "ln -s ../elsewhere/tokens <HOME>/.onenote-cli/msal-cache.json"], skip: { win32: "Git Bash's ln -s copies the file" } });

// Once for a command, whatever the command asks Graph.
signsIn("ls Work", ["ls", "Work"], REFRESHED);
signsIn("read", ["read", "Work/Meetings/Retro", "--html"], REFRESHED);
signsIn("rm with the sha", ["rm", "Work/Meetings/Retro", "--sha", SHA], REFRESHED, { on: "rm-a-308-is-followed" });
signsIn("notebooks create", ["notebooks", "create", "New one"], REFRESHED, { on: "notebooks-create" });
signsIn("cp", ["cp", "Work/Meetings", "Team Notes"], REFRESHED, { on: "cp" });
signsIn("the command fails", ["notebooks", "get", "Nope"], REFRESHED);
signsIn("Graph refuses the new token", LIST, REFRESHED, { on: "status-401" });
signsIn("Graph answers no JSON", LIST, REFRESHED, { on: "not-json", again: true, handback: "fetch's own words; the JavaScript finds the new token in the cache" });

// What the service may answer.
signsIn("no new refresh token", LIST, [[ALICE_RT, tokensFor("alice", 2, { refresh_token: undefined })]]);
signsIn("no ID token", LIST, [[ALICE_RT, tokensFor("alice", 2, {}, null)]]);
signsIn("the scopes are not said", LIST, [[ALICE_RT, tokensFor("alice", 2, { scope: undefined })]]);
signsIn("the scopes in another order and case", LIST, [[ALICE_RT, tokensFor("alice", 2, { scope: ` ${ALL_SCOPES.toUpperCase().split(" ").reverse().join("  ")} EMAIL` })]]);
signsIn("fewer scopes: asked again for every request", ["ls", "Work"], [
  [ALICE_RT, [tokensFor("alice", 2, { scope: "Notes.ReadWrite Files.Read" }), refused("invalid_grant")]],
  ...[2, 3, 4, 5, 6].map((n) => again(n, tokensFor("alice", n + 1, { scope: "Notes.ReadWrite Files.Read" }))),
]);
signsIn("a token for one minute: asked again for every request", ["ls", "Work"], [
  [ALICE_RT, [tokensFor("alice", 2, { expires_in: 60 }), refused("invalid_grant")]],
  ...[2, 3, 4, 5, 6].map((n) => again(n, tokensFor("alice", n + 1, { expires_in: 60 }))),
]);
signsIn("times as text, and one to refresh at", LIST, [[ALICE_RT, tokensFor("alice", 2, { expires_in: "86400", ext_expires_in: "86400 s", refresh_in: "43200" })]]);
signsIn("no extended time", LIST, [[ALICE_RT, tokensFor("alice", 2, { ext_expires_in: undefined, refresh_token_expires_in: 7776000 })]]);
signsIn("fields nobody asked for", LIST, [[ALICE_RT, tokensFor("alice", 2, { key_id: "k", x: { y: 1 }, token_type: "bearer" })]]);
signsIn("a new name in the ID token", LIST, [[ALICE_RT, tokensFor("alice", 2, {}, { name: "Alice Beispiel-Żółć", preferred_username: "alice@new.example" })]]);
signsIn("an ID token of another tenant", LIST, [[ALICE_RT, tokensFor("alice", 2, {}, { tid: "dddddddd-0000-4000-8000-00000000beef", oid: "dddddddd-0000-4000-8000-00000000a11c" })]]);
signsIn("a client id that joined a family", LIST, [[ALICE_RT, tokensFor("alice", 2, { foci: "1" })]]);
signsIn("tokens of somebody who is not signed in", LIST, [[ALICE_RT, tokensFor("bob")]]);

// The service refuses, and the device-code sign-in follows.
const SIGN_IN_AGAIN = [[DEVICE_CODE, showCode], [DEVICE, [PENDING, tokensFor("alice", 7)]]];
signsIn("refused, then signed in with a code", LIST, SIGN_IN_AGAIN);
signsIn("refused, then signed in with a code that is copied", LIST, [[DEVICE_CODE, enterCode], SIGN_IN_AGAIN[1]]);
signsIn("refused, then signed in with a code, for ls Work", ["ls", "Work"], SIGN_IN_AGAIN, { sign: "config,alice-extras,bob" });
signsIn("refused, and somebody else signs in", LIST, [[DEVICE_CODE, showCode], [DEVICE, [PENDING, tokensFor("bob")]]]);
signsIn("refused, and the code before a change", ["notebooks", "create", "New one"], SIGN_IN_AGAIN, { on: "notebooks-create" });
signsIn("refused, and what pages content says first", ["pages", "content", "Work/Meetings/Retro"], SIGN_IN_AGAIN);
signsIn("refused with a suberror", LIST, [[ALICE_RT, refused("invalid_grant", { suberror: "bad_token" })], ...SIGN_IN_AGAIN]);
signsIn("refused at length", LIST, [[ALICE_RT, refused("x".repeat(400))], ...SIGN_IN_AGAIN]);
signsIn("refused in another shape", LIST, [[ALICE_RT, { status: 400, json: { error_description: "No \"error\"" } }], ...SIGN_IN_AGAIN]);
signsIn("tokens, and a word of trouble with them", LIST, [[DEVICE_CODE, showCode], [DEVICE, [PENDING, tokensFor("alice", 7, { error_description: "No \"error\"", error_codes: [1, 2] })]]]);
signsIn("refused with a web page", LIST, [[ALICE_RT, { status: 502, body: "<html>" }], ...SIGN_IN_AGAIN]);
signsIn("a web page for tokens", LIST, [[ALICE_RT, { body: "<html>" }], ...SIGN_IN_AGAIN]);
signsIn("a redirect for tokens", LIST, [[ALICE_RT, { status: 307, headers: { location: "/login/elsewhere" } }], ...SIGN_IN_AGAIN]);
signsIn("the refresh is dropped", LIST, [[ALICE_RT, { drop: true }], ...SIGN_IN_AGAIN]);
signsIn("the refresh is told to wait", LIST, [[ALICE_RT, refused("temporarily_unavailable", {}, 503, { "retry-after": "120" })], ...SIGN_IN_AGAIN]);
signsIn("the code is refused", LIST, []);
signsIn("the code is refused, in German", LIST, [], { env: { LANG: "de_DE.UTF-8" } });
signsIn("nobody answers", LIST, [[ALICE_RT, { drop: true }], [DEVICE_CODE, { drop: true }]]);
signsIn("the sign-in service cannot be reached", LIST, [], { env: { ONENOTE_LOGIN_BASE: "http://127.0.0.1:9" } });
signsIn("the code has to wait", LIST, [[DEVICE_CODE, refused("temporarily_unavailable", { error_codes: [90033, 7] }, 429, { "retry-after": "30" })]]);
signsIn("the code has to wait, and no word of why", LIST, [[DEVICE_CODE, { status: 500, json: {} }]]);
signsIn("the user says no", LIST, [[DEVICE_CODE, showCode], [DEVICE, [PENDING, refused("authorization_declined")]]]);
signsIn("the code runs out", LIST, [[DEVICE_CODE, { json: { ...showCode.json, expires_in: 1, interval: 3 } }], [DEVICE, PENDING]]);
signsIn("the question for the code is dropped", LIST, [[DEVICE_CODE, showCode], [DEVICE, [PENDING, { drop: true }]]]);
signsIn("the question for the code has to wait", LIST, [[DEVICE_CODE, showCode], [DEVICE, refused("authorization_pending", { error_codes: [90033] }, 429, { "retry-after": "1" })]]);
signsIn("the question for the code may wait", LIST, [[DEVICE_CODE, showCode], [DEVICE, [refused("authorization_pending", {}, 400, { "retry-after": "30" }), tokensFor("alice", 7)]]]);

// Not refreshed by the binary, which finds that out before it asks anybody.
const NOT_REFRESHED = "a token cache the binary does not refresh from";
signsIn("no refresh token", LIST, SIGN_IN_AGAIN, { sign: "config,alice-no-rt", handback: NOT_REFRESHED });
signsIn("nobody is signed in", LIST, SIGN_IN_AGAIN, { sign: "config,empty-cache", handback: NOT_REFRESHED });
signsIn("no token cache at all", LIST, SIGN_IN_AGAIN, { sign: "config", handback: NOT_REFRESHED });
signsIn("an account of another client", LIST, SIGN_IN_AGAIN, { sign: "config,alice-other-client", handback: NOT_REFRESHED });
signsIn("another client id in ONENOTE_CLIENT_ID", LIST, SIGN_IN_AGAIN, { sign: "config,alice", env: { ONENOTE_CLIENT_ID: "99999999-8888-4777-8666-555555555555" }, handback: NOT_REFRESHED });
signsIn("two access tokens that fit", LIST, REFRESHED, { sign: "config,alice-two-ats", handback: NOT_REFRESHED });
signsIn("a client id of a family", LIST, REFRESHED, { sign: "config,alice-family", handback: NOT_REFRESHED });
signsIn("an account in MSAL's format before tenant profiles", LIST, REFRESHED, { sign: "config,alice-outdated", handback: NOT_REFRESHED });
signsIn("another authority", LIST, [], { sign: "config-authority,alice", handback: NOT_REFRESHED });
signsIn("a good token that is due to be refreshed", LIST, REFRESHED, { sign: "config,alice-refresh-due", again: true, handback: "MSAL refreshes it behind the command's back" });
signsIn("FORCE_COLOR", LIST, REFRESHED, { env: { FORCE_COLOR: "1" }, handback: "an error would not be printed here, and after the refresh there is no way back" });

// open. The address comes from Graph; what opens it is a stand-in
// (rs/parity/bin). On Windows only what fails before that is run: the
// TypeScript would start a real browser there.
const NO_BROWSER = { win32: "the TypeScript would start a browser" };
const opens = (name, reference, options = {}) => add(`open: ${name}`, ["open", reference], { shows: ["<HOME>/opened"], skip: NO_BROWSER, ...options });
opens("a notebook", "Work");
opens("a section", "Work/Meetings");
opens("a page", "Work/Meetings/Retro");
opens("a page id", `1-${guid(0x401)}`, { graph: scene("open-by-id", [[`/me/onenote/pages/1-${guid(0x401)}`, ok(RETRO)]]) });
opens("an address, as it is", "https://h.example/a b?x=1&y=$(z)#é");
opens("an address in quotes, of another kind", '"onenote:https://h.example/x"');
opens("only a client address", "Work/Meetings/Retro", { graph: scene("open-client-only", [[`${SITE}/onenote/pages/${RETRO.id}`, ok({ ...RETRO, links: { oneNoteWebUrl: null, oneNoteClientUrl: { href: "onenote:https://h.example/client" } } })]]) });
opens("no address", "Work/Meetings/Retro", { graph: scene("open-no-link", [[`${SITE}/onenote/pages/${RETRO.id}`, ok({ id: RETRO.id })]]), skip: undefined });
opens("a notebook id is ambiguous", `0-${guid(0x101)}`, { skip: undefined });
opens("no such notebook", "Nope", { skip: undefined });
opens("no such page", "Work/Meetings/Nope", { skip: undefined });
opens("nothing but slashes", "//", { skip: undefined });
opens("nobody is signed in to ask", "Work", { sign: "config-placeholder", skip: undefined, handback: PLACEHOLDER_ON_WINDOWS });
opens("an address needs no sign-in", "https://h.example/", { sign: "" });

// init
const INIT = ["init"];
add("init: signed in", INIT);
add("init: two accounts", INIT, { sign: "config,bob,alice" });
make(main, "init: the placeholder client id", INIT, { sign: "config-placeholder", handback: PLACEHOLDER_ON_WINDOWS });
back("init: no config.json", "the TypeScript writes one first", INIT, { sign: "" });
signsIn("init", INIT, REFRESHED);

// search --online: Graph's search, and OneDrive for the address of each hit
// (asked for all at once, so the log is compared sorted).
const hit = (summary, { path: at = `${DOCS}/Notebooks/Work/Meetings.one`, title = "Meetings", ...resource } = {}) => ({ hitId: "h", rank: 1, summary, resource: { "@odata.type": "#microsoft.graph.listItem", id: "x", fields: { path: at, title }, ...resource } });
const online = (name, hits, more = [], query = "plan", options = {}) => {
  const answer = Array.isArray(hits) ? ok({ value: [{ searchTerms: ["plan"], hitsContainers: [{ hits, total: hits.length, moreResultsAvailable: false }] }] }) : hits;
  add(`search --online: ${name}`, ["search", query, "--online"], { graph: scene(`online-${name.replace(/[^a-z0-9]+/gi, "-").toLowerCase()}`, [["POST /search/query", answer], ...more]), again: true, ...options });
};
const DRIVE = (file) => `/me/drive/root:/${file}?$select=webUrl`;
const WEB = `https://${HOST}/personal/alice_contoso_example/_layouts/15/Doc.aspx?sourcedoc=%7B${SECTION_GUID}%7D&file=Meetings.one&action=edit`;
online("hits", [
  hit("the <c0>plan</c0> of<ddd/> <b>all</b> "),
  hit("in a folder", { path: `${DOCS}/Shared/Team%20Notes/A%20%26%20B%23.one`, title: "A & B#" }),
  hit("not found", { path: `${DOCS}/Work/Gone.one`, title: "Gone" }),
  hit("<ddd/>", { title: "Dots" }),
  hit("  <x></x><i></i> ", { title: "No text" }),
], [
  [DRIVE("Notebooks/Work/Meetings.one"), ok({ webUrl: `${WEB}&mobileredirect=true&x=1` })],
  [DRIVE("Shared/Team%20Notes/A%20%26%20B%23.one"), ok({ webUrl: WEB })],
]);
online("hits of every shape", [
  { summary: "no resource" },
  { summary: "a name", resource: { name: "Old.one.one", webUrl: `${DOCS}/Old.one` } },
  { summary: "no title", resource: { name: "Other", fields: { path: "https://h.example/elsewhere.one" } } },
  { summary: null, resource: { name: "No summary" } },
  hit("no address there", { path: `${DOCS}/N/a.one` }),
  hit("an empty one", { path: `${DOCS}/N/b.one` }),
  hit("null", { path: `${DOCS}/N/c.one` }),
], [[DRIVE("N/a.one"), ok({ id: "a" })], [DRIVE("N/b.one"), ok({ webUrl: "" })], [DRIVE("N/c.one"), { body: "null", headers: { "content-type": "application/json" } }]]);
online("nothing", []);
online("only what has no text", [hit("<ddd2/>")]);
online("an answer without hits", ok({ value: [{}] }));
online("an answer without a value", ok({}));
online("the query goes as it is", [], [], `"a b" ü \ 'c'`);
online("403", graphError(403, "accessDenied", "Access denied."));
online("a name that cannot be decoded", [hit("x", { path: "https://h.example/Documents/a%zz/b.one" })], [], "plan", { handback: "the TypeScript ends with the runtime's own error" });
online("an address that is none", [hit("x", { path: "Documents/a/b.one" })], [], "plan", { handback: "jsurl.rs does not take it apart" });
add("search --online: -o first", ["search", "-o", "plan"], { graph: "online-hits", again: true });
make(main, "search --online: the placeholder client id", ["search", "plan", "-o"], { sign: "config-placeholder", handback: PLACEHOLDER_ON_WINDOWS });
signsIn("search --online", ["search", "plan", "--online"], REFRESHED, { on: "online-nothing" });

// auth login, as far as it goes without a browser (rs/parity/login.mjs has
// the rest).
const LOGIN = ["auth", "login"];
make(main, "auth login: the placeholder client id", LOGIN, { sign: "config-placeholder", handback: PLACEHOLDER_ON_WINDOWS });
back("auth login: no config.json", "the TypeScript writes one first", LOGIN, { sign: "" });
add("auth login --help", [...LOGIN, "--help"], { sign: "" });
back("auth login: --no-all", YARGS, [...LOGIN, "--no-all"], { sign: "config-placeholder" });
add("auth login: an unknown option", [...LOGIN, "--all"], { sign: "config-placeholder" });

// auth logout
const LOGOUT = ["auth", "logout"];
const logout = (name, args, options = {}) => add(`auth logout: ${name}`, args, { tokens: true, ...options });
logout("the only account", LOGOUT);
logout("by its address", [...LOGOUT, "alice@contoso.example"], { sign: "config,alice,bob" });
logout("by its address in capitals", [...LOGOUT, "BOB@Outlook.example"], { sign: "config,alice,bob" });
logout("two accounts and no address", LOGOUT, { sign: "config,alice,bob" });
logout("an address that is not there", [...LOGOUT, "carol@contoso.example"], { sign: "config,alice,bob" });
logout("an address, and nobody signed in", [...LOGOUT, "carol@contoso.example"], { sign: "config" });
logout("nobody signed in", LOGOUT, { sign: "config" });
logout("an empty token cache", LOGOUT, { sign: "config,empty-cache" });
logout("tokens of two clients", LOGOUT, { sign: "config,alice-other-client,alice" });
logout("what MSAL does not know stays", [...LOGOUT, "alice@contoso.example"], { sign: "config,alice-extras,bob,spaced" });
logout("a guest in another tenant", [...LOGOUT, "alice@contoso.example"], { sign: "config,alice-guest,bob" });
logout("no address, and a guest in another tenant", LOGOUT, { sign: "config,alice-guest" });
logout("under another name of the service", LOGOUT, { sign: "config,alice-other-names" });
logout("--all", [...LOGOUT, "--all"], { sign: "config,alice,bob" });
logout("--all and an address", [...LOGOUT, "--all", "bob@outlook.example"], { sign: "config,alice,bob" });
logout("--all, nobody signed in", [...LOGOUT, "--all"], { sign: "config" });
logout("--all, without a configuration", [...LOGOUT, "--all"], { sign: "alice" });
logout("--all, a token cache that is not JSON", [...LOGOUT, "--all"], { sign: "config,bad-cache" });
make(main, "auth logout: the placeholder client id", LOGOUT, { sign: "config-placeholder", handback: PLACEHOLDER_ON_WINDOWS });
back("auth logout: an address that is not ASCII", "lower case is left to bun", [...LOGOUT, "ALICE@CONTOSO.ÉXAMPLE"], { tokens: true });
back("auth logout: a token cache that is not JSON", "MSAL reads it as empty; not reproduced", LOGOUT, { sign: "config,bad-cache", tokens: true });

// ── output ───────────────────────────────────────────────────────────────────

const spec = (cases) => ({ env: { ONENOTE_CLI_PACKAGE_ROOT: "<HOME>/pkg", TZ: "UTC" }, normalize: [["\r\r\n", "\r\n"]], cases });
write(path.join(HERE, "parity-graph.json"), spec(main));
// A scenery is written as what it has beside another one (graph.mjs reads
// `extends`).
for (const [name, scenery] of Object.entries(SCENES)) {
  const base = ["reads", "contoso"].find((base) => base !== name && Object.keys(SCENES[base]).every((key) => key in scenery));
  const more = Object.entries(scenery).filter(([key, replies]) => !base || JSON.stringify(replies) !== JSON.stringify(SCENES[base][key]));
  write(path.join(GRAPH_DIR, `${name}.json`), { ...(base ? { extends: base } : {}), ...Object.fromEntries(more) });
}

const mode = process.argv[2];
if (mode === "--list") {
  const who = (c) => (typeof c.handback === "string" ? "js" : c.handback ? `rust except ${Object.keys(c.handback).join(", ")}` : "rust");
  for (const c of main) console.log(`${who(c)}\t${c.name}`);
} else if (mode === "--check") {
  const stale = [];
  for (const [file, content] of outputs) if (!fs.existsSync(file) || fs.readFileSync(file, "utf8") !== content) stale.push(path.relative(path.dirname(HERE), file));
  const known = new Set([...outputs.keys()].map((file) => path.basename(file)));
  for (const file of fs.existsSync(GRAPH_DIR) ? fs.readdirSync(GRAPH_DIR) : []) if (!known.has(file)) stale.push(`rs/parity/graph/${file} (not written by this file)`);
  if (stale.length) {
    console.error(`not what rs/parity-graph.gen.mjs writes:\n  ${stale.join("\n  ")}\nrun \`node rs/parity-graph.gen.mjs\` and commit the result`);
    process.exit(1);
  }
} else if (mode) {
  console.error("usage: parity-graph.gen.mjs [--check | --list]");
  process.exit(2);
} else {
  fs.rmSync(GRAPH_DIR, { recursive: true, force: true });
  fs.mkdirSync(GRAPH_DIR, { recursive: true });
  for (const [file, content] of outputs) fs.writeFileSync(file, content);
  console.log(`${main.length} cases (${main.filter((c) => typeof c.handback !== "string").length} for Rust), ${Object.keys(SCENES).length} sceneries`);
}
