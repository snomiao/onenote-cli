#!/usr/bin/env node
// `onenote auth login`, TypeScript against the binary. The parity runner
// cannot do it: somebody has to follow the address the command prints, while
// it waits.
//
//   node rs/parity/login.mjs <binary> [--show] [--only <text>]
//
// Every situation below is played through twice, once with each side, in home
// directories of their own. This process is the browser (it asks the address
// the command listens on, or types the address into the command), and the
// sign-in service, on 127.0.0.1; `xdg-open` and `open` are scripts that write
// down what they are given, so no browser is ever started. The accounts and
// tokens are made up (rs/parity/auth.mjs). Compared are: both outputs, the exit
// code, the address, what the browser is shown, what the service is asked,
// and every file that is left, the token cache byte for byte
// (rs/parity/login-cache.mjs). What is random (the port, the state, the
// challenge, the request's id) is read out of the address the command printed
// and replaced; that they are random, and that the verifier fits the
// challenge, is checked.
//
// After that, what only the binary does: that it hands back or gives up
// before the browser is opened, and that other commands can go on meanwhile.

import { execFile, spawn, spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const args = process.argv.slice(2);
const show = args.includes("--show");
const only = args.includes("--only") ? args[args.indexOf("--only") + 1] : "";
const named = path.resolve(args[0] ?? "");
const windows = process.platform === "win32";
const binary = windows && !fs.existsSync(named) ? `${named}.exe` : named;
if (!args[0] || !fs.existsSync(binary)) {
  console.error("usage: login.mjs <binary> [--show] [--only <text>]");
  process.exit(2);
}
const HERE = path.dirname(fileURLToPath(import.meta.url));
const base = fs.mkdtempSync(path.join(os.tmpdir(), "rustify-parity-login-"));

// ── the sign-in service ──────────────────────────────────────────────────────

const b64url = (value) => Buffer.from(typeof value === "string" ? value : JSON.stringify(value)).toString("base64url");
const SCOPES = "Notes.Read Notes.ReadWrite Notes.Read.All Notes.ReadWrite.All Files.Read Files.Read.All Files.ReadWrite Files.ReadWrite.All Sites.Read.All User.Read profile openid email";
const WHO = {
  alice: { oid: "aaaaaaaa-0000-4000-8000-00000000a11c", tid: "cccccccc-0000-4000-8000-00000000c0de", name: "Alice Example", preferred_username: "alice@contoso.example" },
  bob: { oid: "00000000-0000-0000-0b0b-000000000b0b", tid: "9188040d-6c67-4c5b-b112-36a304b66dad", name: "Bob Example", preferred_username: "bob@outlook.example" },
};
/** What the service answers when the code is good. */
const tokens = (who, more = {}, claims = {}) => ({
  json: {
    token_type: "Bearer",
    scope: SCOPES,
    expires_in: 3600,
    ext_expires_in: 3600,
    access_token: `parity-at-${who}-9`,
    refresh_token: `parity-rt-${who}-9`,
    id_token: `${b64url({ typ: "JWT", alg: "none" })}.${b64url({ ...WHO[who], sub: `sub-${who}`, ver: "2.0", iat: 1765000009, ...claims })}.parity-signature`,
    client_info: b64url({ uid: WHO[who].oid, utid: WHO[who].tid }),
    ...more,
  },
});
let play;
const server = http.createServer((req, res) => {
  const chunks = [];
  req.on("data", (chunk) => chunks.push(chunk));
  req.on("end", async () => {
    const [address, query = ""] = req.url.split("?");
    const body = Buffer.concat(chunks).toString("utf8");
    const headers = ["content-type", "content-length", "x-anchormailbox"].map((name) => `${name}: ${name === "content-length" ? Number(req.headers[name]) - String(play.port).length : (req.headers[name] ?? "(none)")}`);
    const fields = body.split("&").map((field) => {
      const [name, value] = field.split(/=(.*)/s);
      if (name !== "code_verifier") return `  ${field}`;
      const fits = createHash("sha256").update(value).digest("base64url") === play.query.get("code_challenge");
      return `  code_verifier=<${value.length} characters, ${/^[A-Za-z0-9._~-]+$/.test(value) && fits ? "fits" : "DOES NOT FIT"} the challenge>`;
    });
    play.asked.push([`${req.method} ${address}?${query}`, ...headers, ...fields].join("\n"));
    await play.before?.(play);
    const reply = play.reply;
    if (reply.drop) return req.socket.destroy();
    res.writeHead(reply.status ?? 200, { "content-type": "application/json" });
    res.end(reply.body ?? JSON.stringify(reply.json));
  });
});
await new Promise((done) => server.listen(0, "127.0.0.1", done));
const { port } = server.address();

// ── a home directory, and the command in it ──────────────────────────────────

let homes = 0;
function setUp(side, { sign = "config", setup } = {}) {
  const home = path.join(base, `home-${++homes}`);
  const root = path.join(home, "package");
  const at = { side, home, root, cwd: path.join(home, "work"), bin: path.join(home, "bin"), cache: path.join(home, ".onenote-cli", "msal-cache.json") };
  for (const dir of [at.cwd, at.bin]) fs.mkdirSync(dir, { recursive: true });
  if (side === "typescript") {
    const made = spawnSync("sh", [path.join(HERE, "package.sh").replaceAll("\\", "/")], { env: { ...process.env, ONENOTE_CLI_PACKAGE_ROOT: root.replaceAll("\\", "/") }, encoding: "utf8" });
    if (made.status !== 0) throw new Error(made.stderr);
  } else {
    fs.mkdirSync(path.join(root, "src"), { recursive: true });
    fs.writeFileSync(path.join(root, "package.json"), '{"name":"onenote-cli","version":"0.0.0"}');
    fs.writeFileSync(path.join(root, "src", "index.ts"), 'console.log("HANDED BACK");\n');
  }
  if (sign) {
    const made = spawnSync(process.execPath, [path.join(HERE, "auth.mjs"), home, sign], { encoding: "utf8" });
    if (made.status !== 0) throw new Error(made.stderr);
  }
  // The stand-in for a browser.
  for (const name of ["xdg-open", "open"]) fs.writeFileSync(path.join(at.bin, name), `#!/bin/sh\nprintf '%s\\n' "$#" "$@" > "${home}/opened.tmp" && mv "${home}/opened.tmp" "${home}/opened"\n`, { mode: 0o755 });
  setup?.(at);
  return at;
}
function environment({ home, root, bin }, more = {}) {
  const env = {};
  for (const name of ["PATH", "Path", "PATHEXT", "SystemRoot", "SYSTEMROOT", "ComSpec", "TEMP", "TMP", "TMPDIR"]) if (process.env[name] !== undefined) env[name] = process.env[name];
  const PATH = Object.keys(env).find((name) => name.toUpperCase() === "PATH");
  env[PATH] = `${bin}${path.delimiter}${env[PATH]}`;
  return { ...env, HOME: home, USERPROFILE: home, LANG: "en_US.UTF-8", LC_ALL: "en_US.UTF-8", ONENOTE_CLI_PACKAGE_ROOT: root, ONENOTE_GRAPH_BASE: `http://127.0.0.1:${port}/v1.0`, ONENOTE_LOGIN_BASE: `http://127.0.0.1:${port}/login`, ...more };
}
const pause = (ms) => new Promise((done) => setTimeout(done, ms));
async function until(what, true_, ms = 30_000) {
  for (const end = Date.now() + ms; Date.now() < end; await pause(10)) {
    const value = true_();
    if (value) return value;
  }
  throw new Error(`waited for ${what}`);
}

/** Asks the address the command listens on, as the browser does. */
const visit = (at, target, method = "GET", host = "localhost") =>
  new Promise((done) => {
    const req = http.request({ host, port: at.port, path: target, method, headers: { host: `localhost:${at.port}` }, agent: false }, (res) => {
      const chunks = [];
      res.on("data", (chunk) => chunks.push(chunk));
      res.on("end", () => done(`${res.statusCode} ${res.headers["content-type"]}\n${Buffer.concat(chunks).toString("utf8")}`));
    });
    req.on("error", (error) => done(error.code));
    req.end();
  });

/**
 * Plays a situation through: `steps` are what the browser and the user do once
 * the address is there: ["visit", target, method?], ["type", text],
 * ["see", text on stderr], ["end"] (of the input). `<state>` stands for the
 * state in the address.
 */
async function playThrough(side, { steps = [["visit", GOOD]], reply = tokens("alice"), env, terminal, before, sign, setup, command = ["auth", "login"], extra, limit = 60_000 } = {}) {
  const at = setUp(side, { sign, setup });
  play = { reply, before, asked: [], at };
  const words = [...(terminal ? ["python3", path.join(HERE, "terminal.py")] : []), ...(side === "typescript" ? ["bun", path.join(at.root, "src", "index.ts")] : [binary]), ...command];
  const child = spawn(words[0], words.slice(1), { cwd: at.cwd, env: environment(at, env), stdio: ["pipe", "pipe", "pipe"] });
  child.stdin.on("error", () => {});
  if (terminal) child.stdin.end();
  let [stdout, stderr] = ["", ""];
  child.stdout.setEncoding("utf8").on("data", (text) => (stdout += text));
  child.stderr.setEncoding("utf8").on("data", (text) => (stderr += text));
  let ended;
  const done = new Promise((resolve, reject) => {
    child.on("error", reject);
    child.on("close", (code, signal) => resolve((ended = { code: signal ?? code })));
  });
  const timer = setTimeout(() => child.kill("SIGKILL"), limit);
  const printed = () => (terminal ? stdout : stderr);
  const seen = [];
  try {
    await until("the address", () => ended || /press Enter:/.test(printed()));
    const address = /^ {2}(https:\S+)/m.exec(printed())?.[1];
    if (!ended && address) {
      at.address = address;
      play.query = new URL(address).searchParams;
      play.port = at.port = Number(new URL(play.query.get("redirect_uri")).port);
      if (!windows) await until("the browser", () => fs.existsSync(path.join(at.home, "opened")));
      await extra?.(at);
      const fill = (text) => text.replaceAll("<state>", play.query.get("state"));
      for (const [what, text, method] of steps) {
        if (what === "visit") seen.push(`${method ?? "GET"} ${text}\n${await visit(at, fill(text), method)}`);
        else if (what === "type") child.stdin.write(fill(text));
        else if (what === "end") child.stdin.end();
        else await until(JSON.stringify(text), () => ended || printed().includes(text));
      }
    }
    await done;
  } finally {
    clearTimeout(timer);
  }
  const opened = fs.existsSync(path.join(at.home, "opened")) ? fs.readFileSync(path.join(at.home, "opened"), "utf8") : "nothing";
  const random = play.query ? { state: play.query.get("state"), challenge: play.query.get("code_challenge"), id: play.query.get("client-request-id"), port: `${at.port}` } : {};
  const plain = (text) => {
    for (const [what, value] of Object.entries(random)) text = text.replaceAll(value, `<${what}>`);
    return text.replaceAll(JSON.stringify(at.home).slice(1, -1), "<HOME>").replaceAll(at.home, "<HOME>").replace(/client-request-id=[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}/g, "client-request-id=<guid>");
  };
  const cache = spawnSync(process.execPath, [path.join(HERE, "login-cache.mjs"), at.home], { encoding: "utf8" });
  const files = (dir) => (fs.existsSync(dir) ? fs.readdirSync(dir).sort().join(" ") : "(not there)");
  return {
    at,
    random,
    left: { "exit code": `${ended.code}`, stdout: plain(stdout), stderr: plain(stderr), opened: plain(opened), "the browser saw": plain(seen.join("\n")), "the service was asked": plain(play.asked.join("\n")), "token cache": cache.stdout + cache.stderr, "files at home": files(path.dirname(at.cache)), "files here": files(at.cwd) },
  };
}

// ── the tests ────────────────────────────────────────────────────────────────

let failed = 0;
let count = 0;
async function test(name, body, skip) {
  if (!name.includes(only)) return;
  if (skip) return console.log(`  skipped ${name}: ${skip}`);
  count++;
  try {
    await body();
    console.log(`  ok      ${name}`);
  } catch (error) {
    failed++;
    console.log(`  FAILED  ${name}\n    ${error.message.replaceAll("\n", "\n    ")}`);
  }
}
function same(what, is, should) {
  if (JSON.stringify(is) !== JSON.stringify(should)) throw new Error(`${what}: ${JSON.stringify(is)}, not ${JSON.stringify(should)}`);
}
function has(text, ...parts) {
  for (const part of parts) if (!text.includes(part)) throw new Error(`${JSON.stringify(part)} is not in:\n${text}`);
}
/** No token, code or verifier is in what was printed. */
function silent({ stdout, stderr }) {
  if (/parity-(rt|at|signature)/.test(stdout + stderr)) throw new Error("a token was printed");
}

const GOOD = "/?code=parity-code-1&state=<state>&session_state=parity-session";
/** The same on both sides; `expect` is what has to be in it, by name. */
function both(name, options, expect = {}) {
  return test(name, async () => {
    const [ts, rs] = [await playThrough("typescript", options), await playThrough("binary", options)];
    if (show) for (const [what, text] of Object.entries(rs.left)) console.log(`── ${what}\n${text}`);
    const different = Object.keys(ts.left).filter((what) => ts.left[what] !== rs.left[what]);
    if (different.length) throw new Error(different.map((what) => `${what}, TypeScript:\n${ts.left[what]}\n${what}, binary:\n${rs.left[what]}`).join("\n"));
    for (const [what, part] of Object.entries({ "exit code": "0", ...expect })) has(rs.left[what], ...[].concat(part));
    if (/HANDED BACK/.test(rs.left.stdout)) throw new Error("handed back");
    for (const run of [ts, rs]) {
      silent(run.left);
      if (!run.at.address) continue;
      // Everything random is there, and long enough.
      same("the challenge", /^[\w-]{43}$/.test(run.random.challenge), true);
      same("the state", /^[0-9a-f-]{36}$/.test(run.random.state), true);
      if (!windows) same("what was opened", run.left.opened.split("\n"), ["1", /https:\S+/.exec(run.left.stderr + run.left.stdout)[0], ""]);
    }
    for (const what of ["state", "challenge", "id"]) if (rs.random[what] && rs.random[what] === ts.random[what]) throw new Error(`the ${what} is not random`);
  });
}
const FAILED = { "exit code": "1", "token cache": "no token cache" };
const REFUSED = { ...FAILED, stderr: "state mismatch", "the service was asked": "" };
const AGAIN = "Signed in successfully";

await both("the browser comes back", {}, { stdout: "Logged in as alice@contoso.example", "the browser saw": AGAIN, "the service was asked": "fits the challenge" });
await both("somebody else is signed in already", { sign: "config,alice", reply: tokens("bob") }, { stdout: ["Already logged in (1 account):", "Logged in as bob@"], "token cache": ["parity-rt-alice", "parity-rt-bob-9"] });
await both("two are (one of them in two tenants), and one signs in again", { sign: "config,bob,alice-guest" }, { stdout: "Already logged in (3 accounts)" });
await both("the address is pasted", { steps: [["type", "http://localhost:1/?code=parity-code-1&state=<state>\n"]] }, { stdout: "Logged in as" });
await both("only its query is pasted, at the end of the input", { steps: [["type", "  code=parity-code-1&state=<state>#x "], ["end"]] }, { stdout: "Logged in as" });
await both("something else is pasted first", { steps: [["type", "\n  \nhello\r\nhttp://localhost:1/?state=<state>\n"], ["see", "Couldn't find a code in that input — paste the full redirect URL.\nCouldn't"], ["type", "?state=<state>&code=parity-code-1\n"]] }, { stdout: "Logged in as" });
await both("the input ends, and the browser comes back", { steps: [["end"], ["visit", GOOD]] }, { stdout: "Logged in as" });
await both("the browser asks for other things first", {
  steps: [["visit", "/favicon.ico"], ["visit", "/"], ["visit", "/?state=<state>"], ["visit", "/?code=&state=<state>"], ["visit", "/x?code=parity-code-1&state=<state>"], ["visit", "/", "POST"], ["visit", GOOD]],
}, { "the browser saw": ["404", "Waiting for sign-in...", AGAIN] });
await both("a code with escapes", { steps: [["visit", "/?x=%zz&code=parity%2Dcode+1%2B%C3%A9%2F%FF&state=<state>"]] }, { "the service was asked": "code=parity-code%201%2B%C3%A9%2F%EF%BF%BD" });

// A redirect that is not this sign-in's is refused, and its code not used.
for (const [what, target] of [["another state", "/?code=parity-code-1&state=11111111-2222-4333-8444-555555555555"], ["no state", "/?code=parity-code-1"], ["an empty state", "/?code=parity-code-1&state="], ["an error and no state", "/?error=access_denied&error_description=no"]]) {
  await both(`${what} in the browser`, { steps: [["visit", target]] }, { ...REFUSED, "the browser saw": "Sign-in failed" });
  await both(`${what} is pasted`, { steps: [["type", `http://localhost:1${target}\n`]] }, REFUSED);
}
await both("the user says no", { steps: [["visit", "/?error=access_denied&error_description=The+user+said+%22no%22.&state=<state>"]] }, { ...FAILED, stderr: 'Sign-in failed — access_denied: The user said "no".', "the browser saw": "Sign-in failed" });
await both("the user says no, in German", { steps: [["type", "error=access_denied&state=<state>\n"]], env: { LANG: "de_DE.UTF-8", LC_ALL: "de_DE.UTF-8" } }, { ...FAILED, stderr: "Optionen:" });

// What the service may answer.
const refusal = (error, status = 400) => ({ status, json: { error, error_description: "AADSTS70008: The code is no good.", error_codes: [70008], timestamp: "2026-03-08 09:05:07Z", trace_id: "trace", correlation_id: "correlation" } });
await both("the code is refused", { reply: refusal("invalid_grant") }, { ...FAILED, stderr: "invalid_grant" });
await both("the code is refused, and others stay signed in", { sign: "config,bob", reply: refusal("invalid_grant") }, { "exit code": "1", "token cache": "parity-rt-bob" });
await both("the service has a fault", { reply: { status: 503, json: { error: "temporarily_unavailable" } } }, FAILED);
await both("the service does not answer", { reply: { drop: true } }, { ...FAILED, stderr: "network_error" });
await both("no ID token", { reply: tokens("alice", { id_token: undefined }) }, { stdout: "Logged in as (unknown)" });
await both("an ID token that cannot be read", { reply: tokens("alice", { id_token: "parity.signature" }) }, { ...FAILED, stderr: "token_parsing_error" });
await both("an ID token that is no JSON", { reply: tokens("alice", { id_token: "a.b.parity-signature" }) }, { ...FAILED, stderr: "token_parsing_error" });
await both("an ID token without a name", { reply: tokens("alice", {}, { name: undefined, preferred_username: undefined }) }, { stdout: "Logged in as \n" });
await both("fewer scopes, a family, times as text", { sign: "config,alice", reply: tokens("alice", { scope: "Notes.Read Files.Read openid", foci: "1", expires_in: "86400", ext_expires_in: "x", refresh_in: 43200 }) }, { "token cache": "family_id" });
await both("no refresh token", { sign: "config,alice", reply: tokens("alice", { refresh_token: undefined }) }, { "token cache": "parity-rt-alice" });

// The cache as it is found when the tokens are there.
await both("a cache with fields and spaces of its own", { sign: "config,alice-extras,bob,spaced" }, { "token cache": "Unknown" });
await both("an empty cache", { sign: "config,empty-cache" }, { "token cache": "parity-rt-alice-9" });
await both("every account is signed out meanwhile", { sign: "config,bob", before: ({ at }) => fs.unlinkSync(at.cache) }, { "token cache": "parity-rt-alice-9" });
await both("`auth logout --all` in another terminal meanwhile", {
  sign: "config,bob",
  // Each side's own; the TypeScript's removes the cache and nothing else.
  before: async ({ at }) => {
    if (at.side === "typescript") return fs.unlinkSync(at.cache);
    const out = await new Promise((done) => execFile(binary, ["auth", "logout", "--all"], { cwd: at.cwd, env: environment(at), encoding: "utf8" }, (_, stdout, stderr) => done(stdout + stderr)));
    if (fs.existsSync(at.cache) || /HANDED/.test(out)) throw new Error(`auth logout --all: ${out}`);
  },
}, { stdout: "Logged in as alice@contoso.example", "token cache": "parity-rt-alice-9" });
await both("the cache is damaged meanwhile", { sign: "config,bob", before: ({ at }) => fs.writeFileSync(at.cache, '{"Account":{') }, { "token cache": "parity-rt-alice-9" });
await both("somebody else signs in meanwhile", {
  before: ({ at }) => {
    const made = spawnSync(process.execPath, [path.join(HERE, "auth.mjs"), at.home, "bob"], { encoding: "utf8" });
    if (made.status !== 0) throw new Error(made.stderr);
  },
}, { "token cache": ["parity-rt-bob", "parity-rt-alice-9"] });
await both("the client id from ONENOTE_CLIENT_ID, and no directory yet", { sign: "", env: { ONENOTE_CLIENT_ID: "11111111-2222-4333-8444-555555555555" } }, { "files at home": ".keep msal-cache.json" });

await test("the service takes more than two minutes to answer", async () => {
  const { left } = await playThrough("binary", { before: () => pause(125_000), limit: 200_000 });
  has(left.stdout, "Logged in as alice@contoso.example");
  has(left["token cache"], "parity-rt-alice-9");
}, windows && "the same code as elsewhere, and the job has little time there");

const NO_TERMINAL = windows && "no pseudo-terminal there";
for (const [name, options] of [["on a terminal", { sign: "config,bob" }], ["on a terminal, without a state", { steps: [["visit", "/?code=parity-code-1"]] }]]) {
  await test(name, async () => {
    const [ts, rs] = [await playThrough("typescript", { ...options, terminal: true }), await playThrough("binary", { ...options, terminal: true })];
    if (show) console.log(rs.left.stdout);
    for (const what of Object.keys(ts.left)) if (ts.left[what] !== rs.left[what]) throw new Error(`${what}, TypeScript:\n${JSON.stringify(ts.left[what])}\n${what}, binary:\n${JSON.stringify(rs.left[what])}`);
  }, NO_TERMINAL);
}

// ── what only the binary does ────────────────────────────────────────────────

/** Handed back, or given up, before anything was printed, opened or asked. */
async function atOnce(options, code, ...says) {
  const { at, left } = await playThrough("binary", options);
  same("exit code", left["exit code"], code);
  has(left.stdout + left.stderr, ...says);
  if (/Opening browser/.test(left.stderr)) throw new Error(left.stderr);
  same("opened", left.opened, "nothing");
  same("asked", left["the service was asked"], "");
  return at;
}
for (const [what, options] of [
  ["a cache that is not JSON", { sign: "config,bad-cache" }],
  ["an account in the format before tenant profiles", { sign: "config,alice-outdated" }],
  ["no config.json", { sign: "" }],
  ["another authority", { sign: "config-authority" }],
  ["a .env here that names ONENOTE_", { setup: (at) => fs.writeFileSync(path.join(at.cwd, ".env"), "ONENOTE_X=1\n") }],
  ["FORCE_COLOR", { env: { FORCE_COLOR: "1" } }],
]) await test(`${what}: handed back before the browser is opened`, () => atOnce(options, "0", "HANDED BACK"));
await test("a cache with a second name is handed back before the browser is opened", () => atOnce({ sign: "config,bob", setup: (at) => fs.linkSync(at.cache, `${at.cache}.2`) }, "0", "HANDED BACK"), windows && "not looked at there");
await test("a cache that cannot be written is found out before the browser is opened", () => atOnce({ sign: "config,bob", setup: (at) => fs.chmodSync(at.cache, 0o444) }, "1", "cannot be saved"), process.getuid?.() === 0 && "root may write everything");

await test("other commands go on while it waits, and what they save stays", async () => {
  const { left } = await playThrough("binary", {
    sign: "config,bob",
    extra: async (at) => {
      const from = Date.now();
      const out = spawnSync(binary, ["auth", "logout"], { cwd: at.cwd, env: environment(at), encoding: "utf8" });
      same("auth logout", out.stdout, "Logged out bob@outlook.example.\n");
      if (Date.now() - from > 4000) throw new Error("it waited for the sign-in");
    },
  });
  same("exit code", left["exit code"], "0");
  has(left["token cache"], "parity-rt-alice-9");
  if (/parity-rt-bob/.test(left["token cache"])) throw new Error("bob is back");
});
await test("a sign-in that cannot be saved is said, and is an error", async () => {
  const strange = '{"Account":[],"RefreshToken":["parity-rt-somebody"]}';
  const { at, left } = await playThrough("binary", { sign: "config,bob", before: ({ at }) => fs.writeFileSync(at.cache, strange) });
  same("exit code", left["exit code"], "1");
  has(left.stderr, "could not be saved");
  if (/Logged in as|HANDED BACK/.test(left.stdout)) throw new Error(left.stdout);
  same("the cache", fs.readFileSync(at.cache, "utf8"), strange);
});
const sixth = Object.values(os.networkInterfaces()).flat().some((address) => address.address === "::1");
await test("localhost is listened on by both of its addresses, and no other", async () => {
  const outside = Object.values(os.networkInterfaces()).flat().find((address) => address.family === "IPv4" && !address.internal);
  const { left } = await playThrough("binary", {
    extra: async (at) => {
      for (const host of ["127.0.0.1", "::1"]) has(await visit(at, "/", "GET", host), "Waiting for sign-in...");
      if (outside) same("from outside", await visit(at, "/", "GET", outside.address), "ECONNREFUSED");
    },
  });
  same("exit code", left["exit code"], "0");
}, !sixth && "no IPv6 here");

server.close();
fs.rmSync(base, { recursive: true, force: true, maxRetries: 10 });
console.log(`${count - failed} of ${count} sign-in tests passed`);
process.exit(failed ? 1 : 0);
