#!/usr/bin/env node
// Writes the parity cases of the commands that read from Microsoft Graph
// (rs/src/commands.rs): rs/parity-graph.json, rs/parity-graph-handback.json
// and what the stand-in for Graph answers, rs/parity/graph/*.json.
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
//   node <rustify>/templates/parity/parity.mjs --cases rs/parity-graph-handback.json \
//     --rs "node rs/parity/graph.mjs rs/target/release/onenote-cli" --handback ONENOTE_CLI_PACKAGE_ROOT=src/index.ts
//
// and on Linux and macOS the same cases on a terminal, from
// rs/parity-graph-terminal.json, with rs/parity/terminal.py in front of both
// sides (`python3 rs/parity/terminal.py node rs/parity/graph.mjs …`). There
// the cases that fail go back to the JavaScript: yargs's help and the error
// are bun's to colour on a terminal.
//
// Nothing here talks to Microsoft. Each case runs behind rs/parity/graph.mjs,
// a local HTTP server that both sides are pointed at (ONENOTE_GRAPH_BASE,
// src/graph-base.ts), and that answers from a file written here. The sign-in
// is made up (rs/parity/auth.mjs: an invented client id, accounts and
// tokens in the case's own empty HOME). With a valid made-up token the
// TypeScript's MSAL takes it from the cache and asks nobody; the cases in
// which it would go to Microsoft's sign-in service instead (a token that
// has expired, or is due to be refreshed, or is not there) are in
// rs/parity-graph-handback.json, which is only ever run with --handback:
// there the binary alone runs, against a stand-in package, and must hand
// each of them back before the JavaScript would have done anything.
//
// The `after` lines compare what each side asked Graph (the stand-in's log:
// method, address, Content-Type and the made-up token), what each left in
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

/** The address as fetch sends it, as the stand-in's key. */
const at = (route) => {
  const url = new URL(`http://127.0.0.1:1/v1.0${route}`);
  return `GET ${url.pathname}${url.search}`;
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
const handbackOnly = [];
const ON_A_TERMINAL = "on a terminal yargs's help and the error are bun's to colour";
const WAITS_ON_A_TERMINAL = "on a terminal, where a failure would go back, a 429 goes back at once rather than be waited out twice";
const YARGS = "a command line Rust does not read; yargs does";

/**
 * One case. `sign` is what rs/parity/auth.mjs puts in HOME ("" for nothing),
 * `graph` the scenery, `cache` a notebook list to start from ([minutes old,
 * the list]), `again` that the binary hands it back after asking Graph,
 * `pipes` that the binary answers it on pipes only: it fails, and on a
 * terminal yargs's help and the error go back to the JavaScript
 * (rs/parity-graph-terminal.json), `waits` that Graph answers 429 first,
 * which on a terminal goes back as well.
 */
function make(into, name, args, { sign = "config,alice", graph = "contoso", env = {}, files, setup = [], cache, again, pipes, waits, handback, skip } = {}) {
  const lines = ['sh "<REPO>/rs/parity/package.sh"'];
  if (sign) lines.push(`node "<REPO>/rs/parity/auth.mjs" "<HOME>" ${sign}`);
  if (cache) {
    const [minutes, notebooks] = cache;
    const file = `cache-${notebooks.name}`;
    write(path.join(GRAPH_DIR, `${file}.json`), notebooks.list);
    lines.push(`node "<REPO>/rs/parity/notebooks-cache.mjs" write ${CACHE} ${minutes} "<REPO>/rs/parity/graph/${file}.json"`);
  }
  lines.push(...setup);
  if ([...main, ...handbackOnly].some((c) => c.name === name)) throw new Error(`two cases are called ${name}`);
  into.push({
    name,
    args,
    env: { ONENOTE_PARITY_GRAPH: `<REPO>/rs/parity/graph/${graph}.json`, ONENOTE_PARITY_GRAPH_LOG: LOG, ...env },
    ...(files ? { files } : {}),
    setup: lines,
    after: again ? AFTER_AGAIN : AFTER,
    ...(handback ? { handback } : {}),
    ...(pipes ? { pipes: true } : {}),
    ...(waits ? { waits: true } : {}),
    ...(skip ? { skip } : {}),
  });
}
const add = (name, args, options) => make(main, name, args, options);
const back = (name, why, args, options) => make(main, name, args, { ...options, handback: why });
/** A failure: yargs's help and the error on stderr, on pipes. */
const fails = (name, args, options) => make(main, name, args, { ...options, pipes: true });
/** A case whose TypeScript would go to Microsoft: only ever run with --handback. */
const neverRun = (name, why, args, options) => make(handbackOnly, name, args, { ...options, handback: why });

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
make(main, "auth whoami: the placeholder client id", ["auth", "whoami"], { sign: "config-placeholder", pipes: true, handback: PLACEHOLDER_ON_WINDOWS });
make(main, "notebooks list: the placeholder client id", ["notebooks", "list"], { sign: "config-placeholder", pipes: true, handback: PLACEHOLDER_ON_WINDOWS });
back("auth whoami: no config.json", "the TypeScript writes one first", ["auth", "whoami"], { sign: "" });
back("auth whoami: an account in MSAL's format before tenant profiles", "MSAL rewrites the token cache", ["auth", "whoami"], { sign: "config,alice-outdated" });
back("auth whoami: a token cache that is not JSON", "MSAL reads it as empty; not reproduced", ["auth", "whoami"], { sign: "config,bad-cache" });
back("auth whoami: another authority", "only the common authority is read", ["auth", "whoami"], { sign: "config-authority,alice" });
back("auth whoami: --json", YARGS, ["auth", "whoami", "--json"]);
back("auth list: a word more", YARGS, ["auth", "list", "all"]);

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
back("notebooks list: a list that is not a list", "the TypeScript fails on it with a TypeError", ["notebooks", "list"], { graph: notebooksAnswer("value-object", ok({ value: { a: 1 } })), again: true, pipes: true });
back("notebooks list: an answer that is not JSON", "bun's message for it is not reproduced", ["notebooks", "list"], { graph: notebooksAnswer("not-json", { body: "{ not json" }), again: true, pipes: true });
back("notebooks list: a redirect", "fetch follows it", ["notebooks", "list"], {
  graph: scene("redirect", [
    ["/me/onenote/notebooks", { status: 302, headers: { location: "/v1.0/me/onenote/notebooks-moved" } }],
    ["/me/onenote/notebooks-moved", list([WORK])],
  ]),
  again: true,
});
back("notebooks list: the connection is dropped", "fetch's error for it is not reproduced", ["notebooks", "list"], { graph: notebooksAnswer("dropped", { drop: true }), again: true, pipes: true });
back("notebooks list: the 5000-item limit", "the TypeScript then asks OneDrive (for sections and section groups)", ["notebooks", "list"], {
  graph: notebooksAnswer("limit-5000", graphError(400, "10008", "The number of maximum items is exceeded.")),
  again: true,
  pipes: true,
});

// Graph's errors and retries
fails("notebooks list: 401", ["notebooks", "list"], { graph: notebooksAnswer("status-401", graphError(401, "InvalidAuthenticationToken", "Access token has expired or is not yet valid.")) });
fails("notebooks list: 403", ["notebooks", "list"], { graph: notebooksAnswer("status-403", graphError(403, "40004", "The user does not have access to this notebook.")) });
fails("notebooks list: 404", ["notebooks", "list"], { graph: notebooksAnswer("status-404", graphError(404, "itemNotFound", "The resource could not be found.")) });
fails("notebooks list: 500 with an HTML page", ["notebooks", "list"], { graph: notebooksAnswer("status-500", { status: 500, headers: { "content-type": "text/html" }, body: "<html><body>Internal Server Error</body></html>" }) });
fails("notebooks list: 503 without a message", ["notebooks", "list"], { graph: notebooksAnswer("status-503", { status: 503, json: { error: { code: "serviceNotAvailable" } } }) });
fails("notebooks list: 502 with an empty body", ["notebooks", "list"], { graph: notebooksAnswer("status-502", { status: 502, body: "" }) });
fails("notebooks list: an error that is not an object", ["notebooks", "list"], { graph: notebooksAnswer("status-400-text", { status: 400, json: { error: "bad request" } }) });
fails("notebooks list: an error with a number for a message", ["notebooks", "list"], { graph: notebooksAnswer("status-400-number", { status: 400, json: { error: { code: 7, message: 12.5 } } }) });
fails("notebooks list: null", ["notebooks", "list"], { graph: notebooksAnswer("status-400-null", { status: 400, body: "null" }) });
add("notebooks list: 429 with Retry-After, then the list", ["notebooks", "list"], { graph: notebooksAnswer("retry-after", [{ status: 429, headers: { "retry-after": "1" }, json: { error: { code: "TooManyRequests", message: "Slow down" } } }, list([WORK, SCRATCH])]), waits: true });
add("notebooks list: 429 without Retry-After, then the list", ["notebooks", "list"], { graph: notebooksAnswer("retry-backoff", [{ status: 429, body: "" }, list([WORK])]), waits: true });
add("notebooks list: 429 with a Retry-After that is no number, then the list", ["notebooks", "list"], {
  graph: notebooksAnswer("retry-date", [{ status: 429, headers: { "retry-after": "Wed, 21 Oct 2026 07:28:00 GMT" }, body: "" }, list([WORK])]),
  waits: true,
});
fails("notebooks list: 429 six times", ["notebooks", "list"], { graph: notebooksAnswer("retry-out", { status: 429, headers: { "retry-after": "1" }, json: { error: { code: "TooManyRequests", message: "Too many requests" } } }) });
fails("notebooks get: 404", ["notebooks", "get", `1-${guid(0x1ff)}`]);
back("notebooks list: an error under LC_ALL=ja_JP.UTF-8", "yargs's help in another language", ["notebooks", "list"], { graph: "status-404", env: { LC_ALL: "ja_JP.UTF-8" }, pipes: true, again: true });
back("notebooks list: an error under LANG=de_DE.UTF-8", "yargs reads the language from LANG as well; not compared", ["notebooks", "list"], { graph: "status-404", env: { LANG: "de_DE.UTF-8" }, pipes: true, again: true });
add("notebooks list: LANG=de_DE.UTF-8", ["notebooks", "list"], { env: { LANG: "de_DE.UTF-8" } });
fails("notebooks list: an error under LANG=en_US.UTF-8", ["notebooks", "list"], { graph: "status-404", env: { LANG: "en_US.UTF-8" } });

// What hands the whole command back before anything is asked.
back("notebooks list: ONENOTE_CLI_NO_NATIVE=1", "the user's way out", ["notebooks", "list"], { env: { ONENOTE_CLI_NO_NATIVE: "1" } });
back("notebooks list: HTTPS_PROXY", "fetch goes through a proxy the binary does not use", ["notebooks", "list"], { env: { HTTPS_PROXY: "http://127.0.0.1:9" } });
back("notebooks list: a .env here that names ONENOTE_", "bun loads it, and it could set the client id", ["notebooks", "list"], { files: { ".env": "ONENOTE_CACHE_DIR=/nowhere\n" } });
back("notebooks list: --help", YARGS, ["notebooks", "list", "--help"]);
back("notebooks list: --json twice", YARGS, ["notebooks", "list", "--json", "--json"]);
back("notebooks list: --limit 2.5", YARGS, ["notebooks", "list", "--limit", "2.5"]);
back("notebooks list: a word more", YARGS, ["notebooks", "list", "Work"], { pipes: true });
back("notebooks get: a number", YARGS, ["notebooks", "get", "1e3"], { pipes: true });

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
back("ls Work/Q&A 'Ideas': a quote at the end of the path is taken off", "the TypeScript looks in the files of onenote sync", ["ls", "Work/Q&A 'Ideas'"], { again: true, pipes: true });
add("ls Work/Notizen über: a section's name beyond ASCII", ["ls", "Work/Notizen über"]);
add("ls Scratch: a notebook without an address", ["ls", "Scratch"]);
fails("ls Work/Meetings/Retro: a page is no container", ["ls", "Work/Meetings/Retro"]);
fails("ls a/b/c/d without signing in", ["ls", "a/b/c/d"], { sign: "" });
fails("ls Nope: no such notebook", ["ls", "Nope"]);
fails("ls Personal: a notebook on OneDrive for consumers", ["ls", "Personal"]);
fails("ls Work/Nope: no such section", ["ls", "Work/Nope"]);
fails("ls Work/Dup: two sections of that name", ["ls", "Work/Dup"]);
fails("ls Dup: two notebooks of that name", ["ls", "Dup"], {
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
  pipes: true,
});
back("ls: a number", YARGS, ["ls", "2026"], { pipes: true });
back("ls: help", YARGS, ["ls", "help"]);
back("ls: two paths", YARGS, ["ls", "Work", "Meetings"], { pipes: true });

// notebooks get
add("notebooks get: an ID", ["notebooks", "get", WORK.id]);
add("notebooks get: a name", ["notebooks", "get", "Work"]);
add("notebooks get: a name with a blank", ["notebooks", "get", "Team Notes"]);
add("notebooks get: a path to a section", ["notebooks", "get", "Work/Meetings"]);
add("notebooks get: the notebook's address", ["notebooks", "get", WORK.links.oneNoteWebUrl.href]);
add("notebooks get: an address with the ID in it", ["notebooks", "get", `https://graph.microsoft.com/v1.0/me/onenote/notebooks/${WORK.id}`]);
fails("notebooks get: an address on OneDrive for consumers", ["notebooks", "get", PERSONAL.links.oneNoteWebUrl.href]);
fails("notebooks get: Scratch has no ID route", ["notebooks", "get", "Scratch"]);
back("notebooks get: an address with a bad escape", "decodeURIComponent throws; its message is the runtime's", ["notebooks", "get", "https://contoso-my.sharepoint.com/personal/x/Documents/100%"], { pipes: true });
back("notebooks get: nothing", YARGS, ["notebooks", "get"], { pipes: true });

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
fails("sections get: a notebook is no section", ["sections", "get", "Work"]);
fails("sections get: an address without a section", ["sections", "get", "https://onedrive.live.com/redir.aspx?cid=1"]);
back("sections list -n: two filters", YARGS, ["sections", "list", "-n", "Work", "--notebook", "Team Notes"]);
back("sections list: the 5000-item limit", "the TypeScript then lists the notebook's files on OneDrive", ["sections", "list", "Work"], {
  graph: scene("sections-5000", [[`${SITE}/onenote/notebooks/${WORK.id}/sections`, graphError(400, "20102", "The maximum number of items has been exceeded.")]]),
  again: true,
  pipes: true,
});

// section-groups
add("section-groups list", ["section-groups", "list"]);
add("section-groups ls Work", ["section-groups", "ls", "Work"]);
add("section-groups list -n Scratch --json", ["section-groups", "list", "-n", "Scratch", "--json"]);
fails("section-groups list Nope", ["section-groups", "list", "Nope"]);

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
fails("pages get: two pages of that title by path", ["pages", "get", "Work/Meetings/Twin"]);
fails("pages get: no such page", ["pages", "get", "Work/Meetings/Nope"]);
fails("pages get: a section is no page", ["pages", "get", "Work/Meetings"]);
fails("pages get: an address without a page", ["pages", "get", MEETINGS.links.oneNoteWebUrl.href]);
back("pages get: the page lookup is not found", "the TypeScript looks in the files of onenote sync", ["pages", "get", "Work/Meetings/Retro"], {
  graph: scene("page-404", [[`${SITE}/onenote/sections/${MEETINGS.id}/pages${filterPage("Retro")}`, graphError(404, "itemNotFound", "Not found")]]),
  again: true,
  pipes: true,
});

// Never run against the TypeScript: its MSAL would ask Microsoft's sign-in
// service for a token (or show the device code sign-in).
const TO_MICROSOFT = "MSAL would ask Microsoft's sign-in service";
neverRun("notebooks list: an access token that has expired", TO_MICROSOFT, ["notebooks", "list"], { sign: "config,alice-expired" });
neverRun("notebooks list: an access token that expires in two minutes", TO_MICROSOFT, ["notebooks", "list"], { sign: "config,alice-near" });
neverRun("notebooks list: an access token due to be refreshed", TO_MICROSOFT, ["notebooks", "list"], { sign: "config,alice-refresh-due" });
neverRun("notebooks list: no access token", TO_MICROSOFT, ["notebooks", "list"], { sign: "config,alice-no-at" });
neverRun("notebooks list: two access tokens that fit", TO_MICROSOFT, ["notebooks", "list"], { sign: "config,alice-two-ats" });
neverRun("notebooks list: an access token of another client", TO_MICROSOFT, ["notebooks", "list"], { sign: "config,alice-other-client" });
neverRun("notebooks list: an access token without every scope", TO_MICROSOFT, ["notebooks", "list"], { sign: "config,alice-few-scopes" });
neverRun("notebooks list: an empty token cache", TO_MICROSOFT, ["notebooks", "list"], { sign: "config,empty-cache" });
neverRun("notebooks list: another client id in ONENOTE_CLIENT_ID", TO_MICROSOFT, ["notebooks", "list"], { env: { ONENOTE_CLIENT_ID: "99999999-8888-4777-8666-555555555555" } });
neverRun("notebooks list: another authority", TO_MICROSOFT, ["notebooks", "list"], { sign: "config-authority,alice" });
neverRun("ls Work: an access token that has expired", TO_MICROSOFT, ["ls", "Work"], { sign: "config,alice-expired" });
neverRun("pages get: no access token", TO_MICROSOFT, ["pages", "get", RETRO.id], { sign: "config,alice-no-at" });

// ── output ───────────────────────────────────────────────────────────────────

const spec = (cases) => ({ env: { ONENOTE_CLI_PACKAGE_ROOT: "<HOME>/pkg", TZ: "UTC" }, normalize: [["\r\r\n", "\r\n"]], cases });
// `pipes` and `waits` say how a case is written, and are no part of it.
const plainCase = (c) => Object.fromEntries(Object.entries(c).filter(([key]) => key !== "pipes" && key !== "waits"));
// On a terminal a case that goes back there may have asked Graph first.
const onATerminal = (c) => (typeof c.handback === "string" ? c : c.pipes ? { ...c, handback: ON_A_TERMINAL, after: AFTER_AGAIN } : c.waits ? { ...c, handback: WAITS_ON_A_TERMINAL, after: AFTER_AGAIN } : c);
write(path.join(HERE, "parity-graph.json"), spec(main.map(plainCase)));
write(path.join(HERE, "parity-graph-terminal.json"), spec(main.map((c) => plainCase(onATerminal(c)))));
write(path.join(HERE, "parity-graph-handback.json"), spec(handbackOnly));
for (const [name, scenery] of Object.entries(SCENES)) write(path.join(GRAPH_DIR, `${name}.json`), scenery);

const mode = process.argv[2];
if (mode === "--list") {
  const who = (c) => (typeof c.handback === "string" ? "js" : c.handback ? `rust except ${Object.keys(c.handback).join(", ")}` : "rust");
  for (const c of main) console.log(`${who(c)}\t${c.name}`);
  for (const c of handbackOnly) console.log(`js (never run)\t${c.name}`);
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
  console.log(`${main.length} cases (${main.filter((c) => typeof c.handback !== "string").length} for Rust), ${handbackOnly.length} handed back only, ${Object.keys(SCENES).length} sceneries`);
}
