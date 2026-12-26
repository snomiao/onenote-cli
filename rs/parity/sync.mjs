#!/usr/bin/env node
// `onenote sync`, `onenote reindex`, and the searches that sync first or read
// the section files: TypeScript against the binary.
//
//   node rs/parity/sync.mjs <binary> [--show] [--only <text>] [--seed <n>]
//
// This process stands in for Microsoft Graph and, on another port, for the
// host OneDrive sends a file from. The accounts are made up
// (rs/parity/auth.mjs), and so are the notebooks: their section files are
// generated here from a seed, with what such files have in them: titles in
// front of page GUIDs (one begins with half an emoji), text in UTF-8 and in UTF-16 at even and odd bytes,
// checkboxes, attachments, and noise of all kinds. Every situation is played
// through with each side, in a home directory of its own. Compared are the
// output, the exit code, every request with its token, and all files that are
// left: the section files byte for byte, the index row by row and word by
// word (rs/parity/index-rows.ts).
//
// Then what only the binary promises: whichever of the two made the files,
// the other goes on from them to the same result; a sync that is killed at
// any moment leaves nothing broken, and the next one finishes it; and on a
// terminal the last picture is the TypeScript's; and an export prints as it
// goes, and never begins again.

import { spawn, spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const args = process.argv.slice(2);
const option = (name, or) => (args.includes(name) ? args[args.indexOf(name) + 1] : or);
const show = args.includes("--show");
const only = option("--only", "");
const seed = Number(option("--seed", "20261225"));
const binary = path.resolve(args[0] ?? "");
if (!args[0] || !fs.existsSync(binary)) {
  console.error("usage: sync.mjs <binary> [--show] [--only <text>] [--seed <n>]");
  process.exit(2);
}
const HERE = path.dirname(fileURLToPath(import.meta.url));
const base = fs.mkdtempSync(path.join(os.tmpdir(), "rustify-parity-sync-"));

// ── section files ────────────────────────────────────────────────────────────

/** mulberry32 */
function random(state) {
  const next = () => {
    state = (state + 0x6d2b79f5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const below = (n) => Math.floor(next() * n);
  return { below, pick: (of) => of[below(of.length)], chance: (p) => next() < p, bytes: (n) => Buffer.from(Array.from({ length: n }, () => below(256))) };
}

const WORDS = ["plan", "project", "Q3", "budget", "the", "meeting", "with", "Zoë", "naïve", "Übergabe", "会議", "メモ", "計画です", "проект", "план", "한국어", "회의", "ελληνικά", "مرحبا", "नमस्ते", "a", "x", "42", "(v2)", "100%", "tab\there", "C:\\dir", "<b>bold</b>", "&amp;", "☐", "→", "「引用」", "ＦＵＬＬ", "one\u00a0two", "\ufeffmark", "😀", "👩‍👩‍👧", "\u2028", "naı\u0307ve", "ǅ", "é"];
const TITLES = ["Weekly sync", "Weekly sync notes", "Retro", "Plan (v2) | draft", "会議メモ", "Budget 2026", "Q&A", "計画です", "проект план", "回", "ab", ".jpg", ".pdf ", "  spaced  title ", "한국어 회의", "C:\\notes", "ⅣⅤⅥⅦⅧ", "Title 😀 here", "Übergabe", "    ", "İstanbul", "\ude00 half a face", "a very long title ".repeat(9), "a very long title ".repeat(12)];

const guidText = (b) => {
  const h = b.toString("hex");
  const turn = (s) => s.match(/../g).reverse().join("");
  return `${turn(h.slice(0, 8))}-${turn(h.slice(8, 12))}-${turn(h.slice(12, 16))}-${h.slice(16, 20)}-${h.slice(20)}`;
};
const SIZE = Buffer.from([0x10, 0, 0, 0]);
const NOTE_TAGS = Buffer.from([0x89, 0x34, 0x00, 0x40]);
const STATUS = Buffer.from([0x70, 0x34, 0x00, 0x10]);

/** A section file, and the GUIDs of its pages with their titles. */
function sectionFile(r, { pages = r.below(7), length = 6 + r.below(30) } = {}) {
  const parts = [];
  const list = [];
  for (let n = 0; n < pages; n++) {
    const guid = r.bytes(16);
    guid[7] = (guid[7] & 0x0f) | 0x40;
    guid[8] = (guid[8] & 0x3f) | 0x80;
    list.push({ guid, title: r.pick(TITLES) });
  }
  const text = () => Array.from({ length: 1 + r.below(14) }, () => r.pick(WORDS)).join(r.chance(0.1) ? "\n" : " ");
  const anchor = (page) => parts.push(Buffer.from(page.title, "utf16le"), Buffer.alloc(2 * r.below(3)), SIZE, page.guid);
  for (let n = 0; n < length; n++) {
    const page = list.length ? r.pick(list) : undefined;
    const kind = r.below(12);
    if (page && kind < 3) anchor(page);
    else if (kind < 5) parts.push(Buffer.from(text(), "utf8"), Buffer.alloc(r.below(3)));
    else if (kind < 8) parts.push(Buffer.from(text(), "utf16le"), Buffer.alloc(r.below(4)));
    else if (kind === 8) parts.push(r.bytes(r.below(60)));
    else if (kind === 9) parts.push(NOTE_TAGS, r.bytes(r.below(280)), STATUS, r.bytes(8), Buffer.from([r.below(3), r.below(8) ? 0 : 1]));
    else if (kind === 10) parts.push(Buffer.alloc(r.below(1500), r.pick([0, 0xff, 0x20, 0x41])));
    else if (page) parts.push(Buffer.from(page.title, r.pick(["utf8", "utf16le"])), Buffer.from("\n"), Buffer.from(text(), "utf16le"));
  }
  if (r.chance(0.1)) parts.unshift(Buffer.from([0xef, 0xbb, 0xbf]));
  if (r.chance(0.1)) parts.unshift(Buffer.from([0xff, 0xfe]));
  return { bytes: Buffer.concat(parts), pages: list.map((page) => ({ guid: guidText(page.guid), title: page.title.toWellFormed().trim() || "(blank)" })) };
}

const HTML = [
  (t) => `<html><body><p data-tag="to-do">${t}</p><p data-tag="star,to-do:completed">Done <b>it</b> &amp; &#8364;</p></body></html>`,
  (t) => `<html><body><P id="a" data-tag="question, idea" style="x">${t}&nbsp;?</P><li data-tag="star">\n${t}</li></body></html>`,
  (t) => `<html><body><p>${t}</p></body></html>`,
  (t) => `<div data-tag="to-do">${t}<div>inner</div> rest</div><p data-tag="important"> </p><p data-tag="critical">never closed &#128512;`,
];

const DOCS = "https://contoso-my.sharepoint.example/personal/alice/Documents";
const hexGuid = (r) => {
  const b = r.bytes(16);
  b[6] = (b[6] & 0x0f) | 0x40;
  b[8] = (b[8] & 0x3f) | 0x80;
  return b.toString("hex").replace(/^(.{8})(.{4})(.{4})(.{4})/, "$1-$2-$3-$4-");
};

/** Notebooks with `files` section files each, and what Graph says of them. */
function world(at, { names = ["Work", "Team Notes"], files = 3, ...more } = {}) {
  const r = random(at);
  const notebooks = names.map((name, n) => ({
    id: `1-nb-${n}`,
    displayName: name,
    links: { oneNoteWebUrl: { href: `${DOCS}/Note%20books/${encodeURIComponent(name)}?web=1` } },
    files: Array.from({ length: files }, (_, f) => {
      const file = sectionFile(r, more.section);
      const guid = hexGuid(r);
      return {
        name: `${r.pick(["Meetings", "Ideen über", "計画", "Q&A 100% (x)", "a.b"])} ${f}`,
        ...file,
        modified: "2026-03-01T10:00:00Z",
        guid,
        // Some sections Graph has no address for, some pages it does not list.
        listed: r.chance(0.8),
        pages: file.pages.filter(() => r.chance(0.8)).map((page, p) => ({ id: `1-${hexGuid(r)}-${p}`, guid: page.guid, title: r.chance(0.8) ? page.title : `${page.title} (official)`, html: r.pick(HTML)(r.pick(WORDS)) })),
      };
    }),
  }));
  return { notebooks };
}
const pageAddress = (file, page) => `${DOCS}/_layouts/Doc.aspx?sourcedoc=%7B${file.guid}%7D&wd=target%28${encodeURIComponent(file.name).replace(/[()]/g, "")}.one%7C${file.guid}%2F${encodeURIComponent(page.title).replace(/%/g, "%25").replace(/[()]/g, "")}%7C${page.guid.toUpperCase()}%2F%29`;

// ── Microsoft Graph, and the host that has the files ─────────────────────────

let play;
const reply = (res, { status = 200, headers = {}, json, body }) => {
  res.writeHead(status, { ...(json !== undefined ? { "content-type": "application/json" } : {}), ...headers });
  res.end(json !== undefined ? JSON.stringify(json) : (body ?? ""));
};
const missing = { status: 404, json: { error: { code: "itemNotFound", message: "gone" } } };
function listen(handler) {
  const server = http.createServer(handler);
  return new Promise((done) => server.listen(0, "127.0.0.1", () => done(server)));
}
function find(whole) {
  for (const notebook of play.world.notebooks) for (const file of notebook.files) if (`Note books/${notebook.displayName}/${file.name}.one` === whole) return file;
}
function answer(url) {
  const { pathname, searchParams } = new URL(url, "http://x");
  const route = decodeURIComponent(pathname.replace(/^\/v1\.0\/me/, ""));
  const { world } = play;
  const paged = (items) => {
    const from = Number(searchParams.get("$skip") ?? 0);
    const size = play.pageSize ?? 100;
    const next = from + size < items.length ? { "@odata.nextLink": `https://graph.microsoft.com/v1.0/me${pathname.replace(/^\/v1\.0\/me/, "")}?$skip=${from + size}` } : {};
    return { json: { value: items.slice(from, from + size), ...next } };
  };
  if (route === "/onenote/notebooks") return { json: { value: world.notebooks.map(({ files, sections, ...notebook }) => notebook) } };
  let m;
  if ((m = route.match(/^\/drive\/root:\/(.*):\/children$/))) {
    const notebook = world.notebooks.find((n) => `Note books/${n.displayName}` === m[1]);
    if (!notebook || notebook.sections) return missing;
    return { json: { value: [{ name: "Open Notebook.onetoc2", size: 5 }, { size: 1 }, ...notebook.files.map((f) => ({ name: `${f.name}.one`, id: f.guid, size: f.bytes.length, lastModifiedDateTime: f.modified }))] } };
  }
  if ((m = route.match(/^\/drive\/root:\/(.*):\/content$/))) {
    const file = find(m[1]);
    return file ? { status: 302, headers: { location: `http://127.0.0.1:${files.address().port}/f/${file.guid}?tempauth=a.b` } } : missing;
  }
  if ((m = route.match(/^\/drive\/root:\/(.*)$/))) {
    const file = find(m[1]);
    return file?.listed ? { json: { webUrl: `${DOCS}/_layouts/Doc.aspx?sourcedoc=%7B${file.guid.toUpperCase()}%7D&file=x.one&action=edit&mobileredirect=true` } } : missing;
  }
  if ((m = route.match(/^\/onenote\/sections\/0-(.*)\/pages$/))) {
    const file = world.notebooks.flatMap((n) => n.files).find((f) => f.guid === m[1]);
    return file ? paged(file.pages.map((p) => ({ id: p.id, title: p.title, links: { oneNoteWebUrl: { href: pageAddress(file, p) } } }))) : missing;
  }
  if ((m = route.match(/^\/onenote\/pages\/(.*)\/content$/))) {
    const all = world.notebooks.flatMap((n) => [...n.files, ...(n.sections ?? [])]).flatMap((f) => f.pages);
    const page = all.find((p) => p.id === m[1]);
    return page ? { headers: { "content-type": "text/html" }, body: page.html } : missing;
  }
  if ((m = route.match(/^\/onenote\/notebooks\/(.*)\/sections$/))) {
    const notebook = world.notebooks.find((n) => n.id === m[1]);
    return notebook?.sections ? { json: { value: notebook.sections.map((s) => ({ id: s.id, displayName: s.name, lastModifiedDateTime: s.modified })) } } : missing;
  }
  if ((m = route.match(/^\/onenote\/sections\/(.*)\/pages$/))) {
    const section = world.notebooks.flatMap((n) => n.sections ?? []).find((s) => s.id === m[1]);
    return section ? paged(section.pages.map((p) => ({ id: p.id, title: p.title, lastModifiedDateTime: p.modified, links: p.web ? { oneNoteWebUrl: { href: p.web } } : {} }))) : missing;
  }
  return missing;
}
const graph = await listen((req, res) => {
  const { authorization = "(none)" } = req.headers;
  // (A request to the sign-in service has a random id.)
  play.asked.push(`${req.method} ${req.url.replace(/client-request-id=[0-9a-f-]+/, "client-request-id=<id>")} ${authorization}${req.headers["content-type"] ? ` ${req.headers["content-type"]}` : ""}`);
  const fault = play.faults?.find((f) => decodeURIComponent(req.url).includes(f.at) && (f.times === undefined || f.times-- > 0));
  if (fault?.drop) return req.socket.destroy();
  const send = () => reply(res, fault?.reply ?? answer(req.url));
  if (play.delay) setTimeout(send, play.delay());
  else send();
});
const files = await listen((req, res) => {
  play.asked.push(`FILE ${req.url} ${req.headers.authorization ?? "(no token)"}`);
  const fault = play.faults?.find((f) => f.file && req.url.includes("/f/") && (f.times === undefined || f.times-- > 0));
  const file = play.world.notebooks.flatMap((n) => n.files).find((f) => req.url.startsWith(`/f/${f.guid}`));
  if (fault?.cut) {
    res.writeHead(200, { "content-length": file.bytes.length + 10 });
    return res.write(file.bytes, () => setTimeout(() => req.socket.destroy(), 50));
  }
  const send = () => reply(res, { body: file.bytes });
  if (play.delay) setTimeout(send, play.delay());
  else send();
});

// ── the two sides ────────────────────────────────────────────────────────────

let homes = 0;
function setUp({ sign = "config,alice" } = {}) {
  const home = path.join(base, `home-${++homes}`);
  const at = { home, cwd: path.join(home, "work"), root: path.join(home, "package"), stub: path.join(home, "stub") };
  fs.mkdirSync(at.cwd, { recursive: true });
  const made = spawnSync("sh", [path.join(HERE, "package.sh")], { env: { ...process.env, ONENOTE_CLI_PACKAGE_ROOT: at.root }, encoding: "utf8" });
  if (made.status !== 0) throw new Error(made.stderr);
  if (sign) {
    const signed = spawnSync(process.execPath, [path.join(HERE, "auth.mjs"), home, sign], { encoding: "utf8" });
    if (signed.status !== 0) throw new Error(signed.stderr);
  }
  return at;
}
/** Runs one command. `terminal`: on a pseudo-terminal. `kill`: after so many milliseconds. */
async function run(side, at, argv, { env: more = {}, terminal = false, kill } = {}) {
  const env = { PATH: process.env.PATH, HOME: at.home, TMPDIR: process.env.TMPDIR ?? os.tmpdir(), TZ: "UTC", LANG: "en_US.UTF-8", ONENOTE_CLI_PACKAGE_ROOT: at.root, ONENOTE_GRAPH_BASE: `http://127.0.0.1:${graph.address().port}/v1.0`, ONENOTE_LOGIN_BASE: `http://127.0.0.1:${graph.address().port}/login`, ...(terminal ? { TERM: "xterm-256color" } : {}), ...more };
  const index = path.join(at.root, "src", "index.ts");
  const real = `${index}.real`;
  if (!fs.existsSync(real)) fs.copyFileSync(index, real);
  // For the binary, the JavaScript is a stand-in that says it was reached.
  if (side === "binary") fs.writeFileSync(index, 'console.log("HANDED BACK");\n');
  else fs.copyFileSync(real, index);
  let command = side === "binary" ? [binary, ...argv] : ["bun", index, ...argv];
  if (terminal) command = ["python3", "-I", path.join(HERE, "terminal.py"), ...command];
  const child = spawn(command[0], command.slice(1), { cwd: at.cwd, env, stdio: [terminal ? "pipe" : "ignore", "pipe", "pipe"], detached: !!kill });
  child.stdin?.end();
  const out = { stdout: [], stderr: [] };
  for (const name of ["stdout", "stderr"]) child[name].on("data", (chunk) => out[name].push(chunk));
  const timer = kill && setTimeout(() => child.kill("SIGKILL"), kill);
  const code = await new Promise((done) => child.on("close", (code, signal) => done(code ?? signal)));
  clearTimeout(timer);
  return { code, stdout: Buffer.concat(out.stdout).toString("utf8"), stderr: Buffer.concat(out.stderr).toString("utf8") };
}

/** All a command left in the package directory and the cache directory. */
function left(at, { own } = {}) {
  const lines = [];
  const walk = (dir, shown) => {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true }).sort((a, b) => (a.name < b.name ? -1 : 1))) {
      const file = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        lines.push(`${shown}/${entry.name}/`);
        walk(file, `${shown}/${entry.name}`);
      } else if (/^search\.db/.test(entry.name)) continue;
      else {
        const bytes = fs.readFileSync(file);
        if (entry.name.endsWith(".json")) lines.push(`${shown}/${entry.name} ${bytes.toString("utf8").replace(/"cachedAt":"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z"/, '"cachedAt":"<now>"')}`);
        else lines.push(`${shown}/${entry.name} ${bytes.length} ${createHash("sha1").update(bytes).digest("hex")}`);
      }
    }
  };
  const dir = path.join(at.root, ".onenote");
  if (fs.existsSync(dir)) walk(dir, ".onenote");
  if (own && fs.existsSync(own)) walk(own, "cache");
  const rows = spawnSync("bun", [path.join(HERE, "index-rows.ts"), path.join(dir, "search.db")], { encoding: "utf8", maxBuffer: 1 << 28, env: { PATH: process.env.PATH, HOME: at.home, TMPDIR: process.env.TMPDIR ?? os.tmpdir() } });
  lines.push(rows.stdout + rows.stderr);
  return lines.join("\n");
}

const steady = (text) =>
  text
    .replace(/elapsed: \d+m?\d*s(  ETA: \d+m?\d*s)?/g, "elapsed: <time>")
    .replace(/last synced: [^.]*M\./g, "last synced: <time>.")
    .replace(/  in \d+m?\d*s/g, "  in <time>")
    .replace(/speed: \S+( sec\/s)?/g, "speed: <speed>");

let failed = 0;
let done = 0;
function check(name, what, a, b) {
  if (a === b) return true;
  failed++;
  console.log(`FAILED: ${name}: ${what} differ`);
  const [x, y] = [a.split("\n"), b.split("\n")];
  for (let n = 0, shown = 0; n < Math.max(x.length, y.length) && shown < 6; n++) {
    if (x[n] === y[n]) continue;
    shown++;
    let c = 0;
    while (c < (x[n] ?? "").length && x[n][c] === (y[n] ?? "")[c]) c++;
    const cut = (line) => (line === undefined ? "(nothing)" : JSON.stringify(line.slice(Math.max(0, c - 60), c + 200)));
    console.log(`  line ${n + 1}, character ${c + 1}\n    typescript ${cut(x[n])}\n    binary     ${cut(y[n])}`);
  }
  return false;
}

/**
 * One situation: `steps` are command lines (or functions that change
 * something) in one home directory, run by each side. `once`: how often the
 * same was asked is not compared. `expect`: what both sides have to say or
 * leave, as [what, wanted, found] made of the outputs of the commands; it
 * fails where they are wrong in the same way.
 */
async function situation(name, { world: of, steps, sign, faults, pageSize, env, own, terminal, compare = (text) => text, once, expect } = {}) {
  if (!name.includes(only)) return;
  const ends = {};
  for (const side of ["typescript", "binary"]) {
    const at = setUp({ sign });
    const more = typeof env === "function" ? env(at) : env;
    play = { world: structuredClone(of ?? { notebooks: [] }), asked: [], faults: structuredClone(faults), pageSize };
    for (const notebook of play.world.notebooks) for (const file of notebook.files) file.bytes = Buffer.from(file.bytes);
    const outputs = [];
    for (const step of steps) {
      if (typeof step === "function") {
        step(at, play);
        continue;
      }
      const from = play.asked.length;
      const result = await run(side, at, step, { env: more, terminal });
      const plain = (text) => steady(compare(text)).replaceAll(at.home, "<HOME>");
      outputs.push({ stdout: plain(result.stdout), stderr: plain(result.stderr), code: String(result.code), asked: (once ? [...new Set(play.asked.slice(from))] : play.asked.slice(from)).sort().join("\n"), left: left(at, { own: own?.(at) }).replaceAll(at.home, "<HOME>") });
    }
    ends[side] = outputs;
  }
  let good = true;
  ends.typescript.forEach((ts, n) => {
    for (const what of Object.keys(ts)) good = check(`${name}, command ${n + 1}`, what, ts[what], ends.binary[n][what]) && good;
  });
  for (const side of expect ? ["typescript", "binary"] : []) {
    for (const [what, wanted, found] of expect(ends[side])) good = check(`${name}, ${side}`, `${what} (wanted, found)`, String(wanted), String(found)) && good;
  }
  done++;
  if (show || !good) console.log(`${good ? "ok" : "FAILED"}: ${name}`);
  if (show) for (const [n, output] of ends.binary.entries()) console.log(`--- ${n + 1}: ${steps.filter((s) => typeof s !== "function")[n].join(" ")} (exit ${output.code})\n${output.stdout}${output.stderr}`);
}

const touch = (n) => (_, play) => {
  const file = play.world.notebooks[0].files[n];
  file.modified = "2026-04-01T00:00:00Z";
  file.bytes = Buffer.concat([file.bytes, Buffer.from("\0\0\0a new plan was written\0", "utf16le")]);
};
const cacheOf = (at) => path.join(at.root, ".onenote", "cache");
/** The layout from before there were accounts, which `reindex` and the search without an index read as well. */
const flat = (at) => {
  const account = path.join(cacheOf(at), "alice_contoso.example");
  for (const notebook of fs.readdirSync(account)) fs.renameSync(path.join(account, notebook), path.join(cacheOf(at), notebook));
  fs.rmdirSync(account);
};
const removeIndex = (at) => {
  for (const end of ["", "-wal", "-shm"]) fs.rmSync(path.join(at.root, ".onenote", `search.db${end}`), { force: true });
};
/** Section files as versions before this one wrote them: they do not say whose they are. */
const withoutAccount = (at) => {
  for (const file of fs.readdirSync(cacheOf(at), { recursive: true })) {
    if (!file.endsWith(".json")) continue;
    const kept = JSON.parse(fs.readFileSync(path.join(cacheOf(at), file), "utf8"));
    delete kept.account;
    fs.writeFileSync(path.join(cacheOf(at), file), JSON.stringify(kept));
  }
};
/** The pages in the index after a command: whose, where, which. */
const indexed = ({ left }) =>
  left.split("\n").filter((line) => line.startsWith('{"section":')).map((line) => JSON.parse(line)).map((page) => `${page.account} ${page.notebook}/${page.section} ${page.page_guid}`).sort().join("\n");
const tagged = ({ left }) => left.split("\n").filter((line) => line.startsWith('{"section":') && JSON.parse(line).tags).length;
const pagesOf = (output, account) => indexed(output).split("\n").filter((line) => line.startsWith(`${account} `)).map((line) => line.slice(account.length)).join("\n");
const rebuilt = (count) => `Search index rebuilt: ${count} sections indexed.\n`;
const [ALICE, BOB] = ["alice@contoso.example", "bob@outlook.example"];
const SYNC = ["sync"];
const small = world(seed);

/** The screen after `text`, as far as the two programs use a terminal. */
function screen(text) {
  const rows = [[]];
  let [y, x] = [0, 0];
  for (const [whole, params, end, other] of text.matchAll(/\x1b\[([?\d;]*)([A-Za-z])|([\s\S])/gu)) {
    const n = Number(params || 1);
    if (end === "A") y = Math.max(0, y - n);
    else if (end === "G") x = n - 1;
    else if (end === "K") rows[y] = params === "2" ? [] : rows[y].slice(0, x);
    else if (end === "J") {
      rows.length = y + 1;
      rows[y] = rows[y].slice(0, x);
    } else if (end === "m" || end === "h" || end === "l") continue;
    else if (end) throw new Error(`a sequence the test does not know: ${JSON.stringify(whole)}`);
    else if (other === "\r") x = 0;
    else if (other === "\n") {
      if (++y === rows.length) rows.push([]);
    } else rows[y][x++] = other;
  }
  return rows.map((row) => Array.from(row, (c) => c ?? " ").join("").trimEnd()).join("\n").trimEnd();
}

// ── situations ───────────────────────────────────────────────────────────────

await situation("sync: twice, then after a change", { world: small, steps: [SYNC, SYNC, touch(1), SYNC] });
await situation("sync: many files", { world: world(seed + 1, { files: 25 }), steps: [SYNC], pageSize: 2 });
await situation("sync: large files", { world: world(seed + 2, { files: 2, section: { pages: 12, length: 1500 } }), steps: [SYNC] });
await situation("sync: two accounts, the same notebooks", { world: small, sign: "config,alice,bob", steps: [SYNC, ["sync", "-a", "BOB@"], ["sync", "--account", "nobody"]], expect: ([first]) => [["the pages of the second account and of the first", pagesOf(first, BOB), pagesOf(first, ALICE)], ["that there are some", true, pagesOf(first, ALICE) !== ""]] });
await situation("sync: filters", { world: small, steps: [["sync", "-n", "wORK"], ["sync", "-n", "nope"], ["sync", "-n", "team", "-s", " 1"], ["sync", "--section", "nope"]] });
await situation("sync: a cache directory of its own", { world: small, env: (at) => ({ ONENOTE_CACHE_DIR: path.join(at.home, "kept", "here") }), own: (at) => path.join(at.home, "kept", "here"), steps: [SYNC, SYNC] });
await situation("sync: nobody is signed in", { world: small, sign: "config,empty-cache", steps: [SYNC, ["search", "plan"]] });
await situation("sync: the placeholder client id", { world: small, sign: "config-placeholder", steps: [SYNC, ["search", "plan"]] });
await situation("sync: a cache from before there were accounts", { world: small, steps: [SYNC, flat, SYNC] });
await situation("sync: a notebook that has moved, and no notebooks", { world: { notebooks: [] }, steps: [SYNC, ["search", "plan"]] });

const api = {
  notebooks: [
    { id: "1-nb-p", displayName: "Personal", links: { oneNoteWebUrl: { href: "https://onedrive.example/redir.aspx?resid=1" } }, files: [], sections: [
      { id: "0-s1", name: "Groceries", modified: "2026-03-01T00:00:00Z", pages: [
        { id: "0-p1", title: "Milk", modified: "2026-03-02T00:00:00Z", html: HTML[0]("milk & plan") },
        { id: "0-p2", title: "Eggs", web: `${DOCS}/x?wd=target%28a%7C11111111-2222-4333-8444-555555555555%2F%29`, html: HTML[3]("eggs plan") },
        { id: "0-p3", title: "Bread", html: HTML[2]("bread") },
      ] },
      { id: "0-s2", name: "Empty", pages: [] },
      { id: "0-s3", name: "Bad", pages: [{ id: "0-p4", title: "x", web: "%zz", html: "" }] },
    ] },
  ],
};
await situation("sync: a personal account, page by page", { world: api, pageSize: 2, steps: [SYNC, SYNC, ["search", "plan"]] });
await situation("search: a personal account, synced first", { world: api, steps: [["search", "#todo"]] });
await situation("search: synced first", { world: small, steps: [["search", "plan"], ["search", "plan", "-c"]] });
await situation("search: synced first, two accounts", { world: small, sign: "config,alice,bob", steps: [["search", "#todo", "-g"]] });
await situation("search: synced first, but Graph refuses", { world: small, faults: [{ at: "/onenote/notebooks", reply: { status: 403, json: { error: { code: "10008", message: "The list has more than 5,000 OneNote items" } } } }], steps: [["search", "plan"], ["search", "plan"]] });

// One notebook's address, however odd, does not end the sync of the others.
const ADDRESSES = [
  ["C^2", `${DOCS}/Note books/C^2`],
  ["Fragment", `${DOCS}/Note%20books/Fragment#top`],
  ["Backslash", `${DOCS.replaceAll("/", "\\")}\\Note books\\Backslash?web=1`],
  ["Space", ` ${DOCS}/Note%20books/Space `],
  ["Line break", `${DOCS}/Note%20books/Line%20\nbreak`],
  ["Dots", `${DOCS}/x/../Note%20books/./Dots`],
  ["Host é", `https://contosé.example/Documents/Note%20books/Host%20%C3%A9`],
  ["Host _", `https://contoso_my.example/Documents/Note%20books/Host%20_`],
  ["Credentials", `https://a:b@contoso.example/Documents/Note%20books/Credentials`],
  ["Scheme", `onenote:${DOCS}/Note%20books/Scheme`],
  ["No folder", "onenote:somewhere"],
  ["Ordinary", `${DOCS}/Note%20books/Ordinary?web=1`],
];
const odd = world(seed + 8, { names: ADDRESSES.map(([name]) => name), files: 1 });
odd.notebooks.forEach((notebook, n) => (notebook.links.oneNoteWebUrl.href = ADDRESSES[n][1]));
await situation("sync: odd notebook addresses", { world: odd, steps: [SYNC, SYNC, ["search", "plan"]] });
await situation("search: synced first, odd notebook addresses", { world: odd, steps: [["search", "plan"]] });
const none = structuredClone(small);
none.notebooks[0].links.oneNoteWebUrl.href = "https://no host/Documents/x";
// (Which address it was, the runtime's message does not say.)
await situation("sync: a notebook address that is none", { world: none, steps: [SYNC], compare: (text) => text.replace(/"[^"]*" cannot be parsed as a URL\./, "Invalid URL"), expect: ([first]) => [["exit code", 1, first.code]] });

const fault = (name, faults, steps = [SYNC, SYNC], more) => situation(`sync: ${name}`, { world: small, faults, steps, ...more });
await fault("a file is not to be had", [{ at: ":/content", times: 1, reply: missing }]);
// bun asks again for as long as it has a connection left that was used before,
// which depends on how fast the folders were listed: how often is not compared.
await fault("a connection is lost with a file", [{ at: ":/content", drop: true }], [SYNC], { once: true });
await fault("half a file", [{ file: true, times: 1, cut: true }], [SYNC, SYNC, ["search", "plan"]]);
await fault("Graph is busy", [{ at: ":/content", times: 2, reply: { status: 429, headers: { "retry-after": "1" } } }]);
await fault("the notebooks are not JSON", [{ at: "/onenote/notebooks", times: 1, reply: { body: "<html>" } }]);
await fault("a folder that cannot be listed", [{ at: "Work:/children", times: 1, reply: { status: 500 } }]);
await fault("the pages end in an error", [{ at: "/pages?", times: 2, reply: { json: { value: null } } }]);
await fault("a page's HTML is not to be had", [{ at: "/onenote/pages/", times: 4, reply: missing }]);
await fault("a file on a host without TLS", [{ at: ":/content", times: 1, reply: { status: 302, headers: { location: "/v1.0/me/drive/root:/nowhere:/content" } } }]);
await situation("sync: tags that came later", { world: small, faults: [{ at: "/onenote/pages/", times: 100, reply: missing }], steps: [SYNC, (_, play) => (play.faults = []), SYNC, SYNC] });

// An account that fails is named, with the reason, and the exit code is 1;
// the others are still synced.
const refused = { reply: { status: 403, json: { error: { code: "accessDenied", message: "not today" } } } };
await situation("sync: one account of two fails", {
  world: small, sign: "config,alice,bob", faults: [{ at: "/onenote/notebooks", times: 1, ...refused }], steps: [SYNC, SYNC],
  expect: ([first, second]) => [
    ["what is said", `Sync failed for ${ALICE}: Graph API 403: not today\n`, first.stderr],
    ["exit code", 1, first.code],
    ["pages of the account that failed", "", pagesOf(first, ALICE)],
    ["that the other one is synced", true, pagesOf(first, BOB) !== ""],
    ["exit code of the next sync", "0 ", `${second.code} ${second.stderr}`],
  ],
});
await situation("sync: every account fails", {
  world: small, sign: "config,alice,bob", faults: [{ at: "/onenote/notebooks", ...refused }], steps: [SYNC],
  expect: ([first]) => [["what is said", `Sync failed for ${ALICE}: Graph API 403: not today\nSync failed for ${BOB}: Graph API 403: not today\n`, first.stderr], ["exit code", 1, first.code]],
});
await situation("sync: a sign-in that was withdrawn", {
  world: small, sign: "config,alice-expired,bob", once: true, steps: [SYNC],
  faults: [{ at: "/token", reply: { status: 400, json: { error: "invalid_grant", error_description: "AADSTS50173: The grant was revoked.", error_codes: [50173], correlation_id: "c", trace_id: "t" } } }],
  expect: ([first]) => [["exit code", 1, first.code], ["that the account is named", true, first.stderr.includes(`Sync failed for ${ALICE}: `)], ["that the other one is synced", true, pagesOf(first, BOB) !== ""]],
});
// (The binary's message ends with where the index is.)
await situation("sync: the index cannot be opened", {
  world: small, compare: (text) => text.replace(/: \S*search\.db$/m, ""), steps: [(at) => fs.mkdirSync(path.join(at.root, ".onenote", "search.db"), { recursive: true }), SYNC],
  expect: ([first]) => [["exit code", 1, first.code], ["that the account is named", true, first.stderr.startsWith(`Sync failed for ${ALICE}: `)]],
});
await situation("sync: an account fails, on a terminal", {
  world: small, faults: [{ at: "/onenote/notebooks", ...refused }], terminal: true, compare: screen, steps: [SYNC],
  expect: ([first]) => [["exit code", 1, first.code], ["what is said last", `Sync failed for ${ALICE}: Graph API 403: not today`, first.stdout.trimEnd().split("\n").at(-1)]],
});

await situation("reindex: files under an account", {
  world: small, steps: [SYNC, ["reindex"], ["search", "plan"], ["search", "plan", "-a", ALICE], SYNC, SYNC],
  expect: ([first, reindex, , found, again]) => [
    ["what is said", rebuilt(6), reindex.stdout],
    ["the pages after the reindex", indexed(first), indexed(reindex)],
    ["that the search finds some", false, found.stdout.includes("No results")],
    ["the tags after the next sync", tagged(first), tagged(again)],
    ["that there are tags", true, tagged(first) > 0],
  ],
});
await situation("reindex: two accounts, the same notebooks", {
  world: small, sign: "config,alice,bob", steps: [SYNC, ["reindex"], SYNC],
  expect: ([first, reindex, again]) => [["what is said", rebuilt(12), reindex.stdout], ["the pages after the reindex", indexed(first), indexed(reindex)], ["the tags after the next sync", tagged(first), tagged(again)]],
});
await situation("reindex: files of an older version, which do not say whose they are", {
  world: small, sign: "config,alice,bob", steps: [SYNC, withoutAccount, ["reindex"], SYNC],
  expect: ([first, reindex, again]) => [["the pages after the reindex", indexed(first), indexed(reindex)], ["the pages after the next sync", indexed(first), indexed(again)]],
});
// What a reindex of an older version left behind: an index without a page,
// and section files that are up to date.
await situation("sync: the index has lost its pages", {
  world: small, sign: "config,alice,bob", steps: [SYNC, withoutAccount, removeIndex, SYNC, ["search", "plan"], removeIndex, ["reindex"], SYNC],
  expect: ([first, again, , , last]) => [
    ["the pages after the next sync", indexed(first), indexed(again)],
    ["the tags after the next sync", tagged(first), tagged(again)],
    ["how many files were downloaded again", 0, again.asked.split("\n").filter((line) => line.startsWith("FILE")).length],
    ["the pages after a reindex without the old index and a sync", indexed(first), indexed(last)],
  ],
});
await situation("search: files under an account, without an index", {
  world: small, steps: [SYNC, removeIndex, ["search", "plan"]],
  expect: ([, found]) => [["that the search finds some", false, found.stdout.includes("No results")]],
});
await situation("reindex: files under notebooks", { world: world(seed + 3, { files: 12 }), steps: [SYNC, flat, ["reindex"], ["search", "plan"], ["search", "#todo"], removeIndex, ["reindex"]] });
await situation("reindex: nothing is cached", { steps: [["reindex"], (at) => fs.mkdirSync(cacheOf(at)), ["reindex"], ["search", "plan"]] });
await situation("reindex: files that are none", {
  world: small,
  steps: [SYNC, flat, (at) => {
    const dir = path.join(cacheOf(at), "Work");
    fs.writeFileSync(path.join(dir, "broken.json"), '{"section":"x"');
    fs.writeFileSync(path.join(dir, "null.json"), "null");
    fs.writeFileSync(path.join(dir, "nameless.json"), '{"pages":[{"title":"Plan"}]}');
    fs.writeFileSync(path.join(dir, "bare.json"), '{"section":"S","notebook":"N","pages":[{"title":"Plan","body":"the plan of it all"}]}');
    fs.writeFileSync(path.join(dir, "account.json"), '{"section":"S2","notebook":"N","webUrl":"https://x.example/a?b=c","account":"a@b.example","lastModified":"2026-01-01T00:00:00Z","pages":[{"title":"Plan )|\\\\","body":"plan","pageGuid":"g-1"},{"title":"half \\ud83d","body":"half \\ude00 plan"}]}');
    fs.mkdirSync(path.join(dir, "dir.json"));
    fs.writeFileSync(path.join(cacheOf(at), "loose.json"), "{}");
  }, ["reindex"], ["search", "plan"]],
});
// (With the -wal file a sync leaves: on macOS an index without it is handed
// back, whatever is in it.)
const noDatabase = (at) => {
  fs.writeFileSync(path.join(at.root, ".onenote", "search.db"), "not a database\n".repeat(500));
  fs.writeFileSync(path.join(at.root, ".onenote", "search.db-wal"), "");
};
await situation("reindex: the index is none", { world: small, steps: [SYNC, flat, removeIndex, noDatabase, ["search", "plan"], ["reindex"]] });

const QUERIES = ["plan", "会議", "the", "PLAN", "budget Q3", "план", "Weekly sync", "😀", "nothing like it", "#todo", "x"];
await situation("search: the section files, without an index", { world: world(seed + 4, { files: 10 }), steps: [SYNC, flat, removeIndex, ...QUERIES.map((query) => ["search", query]), ["search", "plan", "-g"], ["search", "plan", "-c", "-l", "3"]] });
await situation("search: the section files, without the .one files", {
  world: world(seed + 5, { files: 10 }),
  steps: [SYNC, flat, removeIndex, (at) => {
    for (const notebook of fs.readdirSync(cacheOf(at))) for (const file of fs.readdirSync(path.join(cacheOf(at), notebook))) if (file.endsWith(".one")) fs.rmSync(path.join(cacheOf(at), notebook, file));
  }, ...QUERIES.map((query) => ["search", query]), ["reindex"]],
});
await situation("search: a query the index does not take", { world: small, steps: [SYNC, flat, ["search", '"plan'], ["search", "plan AND"], ["search", "OR"], ["search", "title: AND x"], ["search", "nope:plan OR x"]] });

// Whoever made the files, the other goes on from them.
async function interchange() {
  const name = "interchange";
  if (!name.includes(only)) return;
  const ends = [];
  for (const sides of [["typescript", "typescript"], ["typescript", "binary"], ["binary", "typescript"], ["binary", "binary"]]) {
    const at = setUp();
    play = { world: structuredClone(small), asked: [] };
    for (const notebook of play.world.notebooks) for (const file of notebook.files) file.bytes = Buffer.from(file.bytes);
    await run(sides[0], at, SYNC);
    touch(1)(at, play);
    play.asked = [];
    const second = await run(sides[1], at, SYNC);
    const found = await run(sides[0], at, ["search", "plan"]);
    ends.push([steady(second.stdout), steady(found.stdout), play.asked.sort().join("\n"), left(at)].join("\n"));
  }
  for (const [n, end] of ends.entries()) check(name, ["", "typescript then binary", "binary then typescript", "binary twice"][n], ends[0], end);
  done++;
}
await interchange();

// Killed at any moment: what is there is whole, and the next sync finishes it.
async function killed() {
  const name = "killed";
  if (!name.includes(only)) return;
  const r = random(seed);
  const slow = () => 1 + r.below(12);
  const play_ = () => {
    play = { world: structuredClone(small), asked: [], delay: slow };
    for (const notebook of play.world.notebooks) for (const file of notebook.files) file.bytes = Buffer.from(file.bytes);
  };
  play_();
  const whole = setUp();
  const started = Date.now();
  await run("binary", whole, SYNC);
  const takes = Date.now() - started;
  const want = left(whole);
  let stopped = 0;
  for (let turn = 0; turn < 12; turn++) {
    play_();
    const at = setUp();
    for (let again = 0; again < 3; again++) {
      const { code } = await run("binary", at, SYNC, { kill: 5 + r.below(takes) });
      if (code === "SIGKILL") stopped++;
      const cache = cacheOf(at);
      for (const file of fs.existsSync(cache) ? fs.readdirSync(cache, { recursive: true }) : []) {
        if (!file.endsWith(".json")) continue;
        const kept = JSON.parse(fs.readFileSync(path.join(cache, file), "utf8"));
        if (fs.statSync(path.join(cache, file.replace(/\.json$/, ".one"))).size !== kept.rawSize) check(name, "a section file and its .json file", "", file);
      }
      const rows = left(at).split("\n").find((line) => line.startsWith('[{"integrity_check"'));
      if (rows && rows !== '[{"integrity_check":"ok"}]') check(name, "integrity", "ok", rows);
    }
    await run("binary", at, SYNC);
    const end = left(at).split("\n").filter((line) => !/\/\.sync-\d+\.new /.test(line)).join("\n");
    if (!check(name, "an uninterrupted sync and one that was killed", want, end)) break;
  }
  if (stopped < 12) check(name, "enough of them killed", "12", String(stopped));
  // A reindex that is killed leaves the old index.
  const at = setUp();
  play = { world: world(seed + 6, { files: 25, section: { pages: 6, length: 300 } }), asked: [] };
  await run("binary", at, SYNC);
  flat(at);
  await run("binary", at, ["reindex"]);
  const index = left(at);
  for (let turn = 0; turn < 10; turn++) {
    await run("binary", at, ["reindex"], { kill: 3 + r.below(120) });
    if (!check(name, "the index before and after a reindex that was killed", index, left(at))) break;
  }
  done++;
}
await killed();

for (const [name, env] of [["on a terminal", {}], ["on a terminal in CI", { CI: "true" }]]) {
  await situation(`sync: ${name}`, { world: world(seed + 7, { files: 2 }), sign: "config,alice,bob", env, terminal: true, compare: screen, steps: [SYNC, SYNC, ["sync", "-n", "nope"]] });
}

// An export says what it has written while it is still at it, and does not
// begin again when a page fails: the page comes 900 ms after the first one
// (rs/parity/graph/page-fails.json).
async function live() {
  const name = "live: an export, a page of which fails late";
  if (!name.includes(only)) return;
  const at = setUp();
  const log = path.join(at.home, "graph.log");
  fs.writeFileSync(path.join(at.root, "src", "index.ts"), 'console.log("HANDED BACK");\n');
  const env = { PATH: process.env.PATH, HOME: at.home, TZ: "UTC", LANG: "en_US.UTF-8", ONENOTE_CLI_PACKAGE_ROOT: at.root, ONENOTE_PARITY_GRAPH: path.join(HERE, "graph", "page-fails.json"), ONENOTE_PARITY_GRAPH_LOG: log };
  const child = spawn(process.execPath, [path.join(HERE, "graph.mjs"), binary, "export", "Work/Meetings", "s"], { cwd: at.cwd, env, stdio: ["ignore", "pipe", "pipe"] });
  let [text, listed] = ["", 0];
  for (const stream of [child.stdout, child.stderr]) stream.on("data", (chunk) => {
    text += chunk;
    if (!listed && /Meetings: 2 page\(s\)/.test(text)) listed = Date.now();
  });
  const code = await new Promise((over) => child.on("close", over));
  check(name, "exit code", "1", String(code));
  check(name, "that the list comes before the pages do", "yes", listed && Date.now() - listed > 600 ? "yes" : text);
  check(name, "who answers", "no", text.includes("HANDED BACK") ? "yes" : "no");
  const asked = fs.readFileSync(log, "utf8").split("\n").filter((line) => line.includes("/content"));
  check(name, "how often a page is asked for", String(new Set(asked).size), String(asked.length));
  done++;
}
await live();

graph.close();
files.close();
graph.closeAllConnections();
files.closeAllConnections();
fs.rmSync(base, { recursive: true, force: true });
console.log(`sync test: ${done} situations, ${failed} failure(s)`);
process.exit(failed ? 1 : 0);
