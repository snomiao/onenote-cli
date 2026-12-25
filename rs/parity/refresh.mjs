#!/usr/bin/env node
// What the parity cases cannot show of the binary's sign-in (rs/src/login.rs,
// rs/src/persist.rs), because the TypeScript does not do it, or because it
// takes more than one command: that a refresh token which was replaced is not
// lost, whatever happens at that moment.
//
//   node rs/parity/refresh.mjs <binary>
//
// The sign-in service and Graph are a stand-in on 127.0.0.1 in this process,
// the accounts and tokens are made up (rs/parity/auth.mjs), and every command
// runs in a home directory of its own under the system's temporary one. The
// stand-in gives every refresh token one use: the second time it is refused,
// as after a rotation.

import { spawn, spawnSync } from "node:child_process";
import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const named = path.resolve(process.argv[2] ?? "");
const binary = process.platform === "win32" && !fs.existsSync(named) ? `${named}.exe` : named;
if (!process.argv[2] || !fs.existsSync(binary)) {
  console.error("usage: refresh.mjs <binary>");
  process.exit(2);
}
const HERE = path.dirname(fileURLToPath(import.meta.url));
const windows = process.platform === "win32";
const base = fs.mkdtempSync(path.join(os.tmpdir(), "rustify-parity-refresh-"));

// ── the stand-in ─────────────────────────────────────────────────────────────

const b64url = (value) => Buffer.from(JSON.stringify(value)).toString("base64url");
const ALICE = { oid: "aaaaaaaa-0000-4000-8000-00000000a11c", tid: "cccccccc-0000-4000-8000-00000000c0de", name: "Alice Example", preferred_username: "alice@contoso.example", sub: "sub-alice" };
const SCOPES = "Notes.Read Notes.ReadWrite Notes.Read.All Notes.ReadWrite.All Files.Read Files.Read.All Files.ReadWrite Files.ReadWrite.All Sites.Read.All";
let state;
const server = http.createServer((req, res) => {
  const chunks = [];
  req.on("data", (chunk) => chunks.push(chunk));
  req.on("end", async () => {
    const json = (status, value) => {
      res.writeHead(status, { "content-type": "application/json" });
      res.end(JSON.stringify(value));
    };
    if (!req.url.startsWith("/login/")) {
      const good = req.headers.authorization === `Bearer parity-at-${state.n}` || req.headers.authorization === "Bearer parity-at-ts";
      state.graph.push(good);
      return good ? json(200, { value: [] }) : json(401, { error: { code: "InvalidAuthenticationToken", message: "not the newest token" } });
    }
    const asked = Object.fromEntries(new URLSearchParams(Buffer.concat(chunks).toString("utf8")));
    state.logins.push(asked.grant_type ?? "devicecode");
    if (asked.refresh_token !== state.good) return json(400, { error: "invalid_grant", error_description: "used before" });
    state.good = `parity-rt-${++state.n}`;
    const answer = JSON.stringify({ token_type: "Bearer", scope: SCOPES, expires_in: 3600, ext_expires_in: 3600, access_token: `parity-at-${state.n}`, refresh_token: state.good, id_token: `${b64url({ alg: "none" })}.${b64url(ALICE)}.parity-signature`, client_info: b64url({ uid: ALICE.oid, utid: ALICE.tid }) });
    await state.before?.();
    res.writeHead(200, { "content-type": "application/json", "content-length": answer.length });
    res.flushHeaders();
    await state.between?.();
    res.end(answer);
  });
});
await new Promise((done) => server.listen(0, "127.0.0.1", done));
const { port } = server.address();

// ── a home directory, and commands in it ─────────────────────────────────────

let homes = 0;
function setUp({ sign = "config,alice-expired", ...more } = {}) {
  const home = path.join(base, `home-${++homes}`);
  const root = path.join(home, "package");
  fs.mkdirSync(path.join(root, "src"), { recursive: true });
  // The JavaScript a command is handed back to only says so.
  fs.writeFileSync(path.join(root, "package.json"), '{"name":"onenote-cli","version":"0.0.0"}');
  fs.writeFileSync(path.join(root, "src", "index.ts"), 'console.log("HANDED BACK");\n');
  const made = spawnSync(process.execPath, [path.join(HERE, "auth.mjs"), home, sign], { encoding: "utf8" });
  if (made.status !== 0) throw new Error(made.stderr);
  state = { n: 1, good: "parity-rt-alice", logins: [], graph: [], ...more };
  const cache = path.join(home, ".onenote-cli", "msal-cache.json");
  return { home, root, cache, read: () => JSON.parse(fs.readFileSync(cache, "utf8")) };
}
const environment = ({ home, root }) => {
  const env = {};
  for (const name of ["PATH", "Path", "PATHEXT", "SystemRoot", "SYSTEMROOT", "ComSpec", "TEMP", "TMP", "TMPDIR"]) if (process.env[name] !== undefined) env[name] = process.env[name];
  return { ...env, HOME: home, USERPROFILE: home, LANG: "en_US.UTF-8", LC_ALL: "en_US.UTF-8", ONENOTE_CLI_PACKAGE_ROOT: root, ONENOTE_GRAPH_BASE: `http://127.0.0.1:${port}/v1.0`, ONENOTE_LOGIN_BASE: `http://127.0.0.1:${port}/login` };
};
function start(at, command = [binary, "notebooks", "list"]) {
  const child = spawn(command[0], command.slice(1), { cwd: at.home, env: environment(at), stdio: ["ignore", "pipe", "pipe"] });
  let output = "";
  for (const stream of [child.stdout, child.stderr]) stream.on("data", (chunk) => (output += chunk));
  const done = new Promise((resolve, reject) => {
    child.on("error", reject);
    child.on("close", (code, signal) => resolve({ code, signal, output }));
  });
  return { child, done };
}
const run = (at, command) => start(at, command).done;
const pause = (ms) => new Promise((done) => setTimeout(done, ms));

// ── the tests ────────────────────────────────────────────────────────────────

let failed = 0;
let count = 0;
async function test(name, body, skip) {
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
/** The command ended as it should, and no token is in what it printed. */
function ended({ code, signal, output }, should = 0) {
  if (/parity-(rt|at|dc)/.test(output)) throw new Error("a token was printed");
  if ((signal ?? code) !== should) throw new Error(`ended with ${signal ?? code}, not ${should}:\n${output}`);
}
const secrets = (cache) => Object.values(cache.RefreshToken).map((token) => token.secret);
const leftovers = (at) => fs.readdirSync(path.dirname(at.cache)).filter((name) => name.startsWith("msal-cache.json."));

await test("eight commands at once refresh once, and all succeed", async () => {
  const at = setUp({ before: () => pause(300) });
  for (const result of await Promise.all(Array.from({ length: 8 }, () => run(at)))) ended(result);
  same("requests for a token", state.logins, ["refresh_token"]);
  same("Graph's answers", state.graph, Array(8).fill(true));
  same("the refresh token kept", secrets(at.read()), [state.good]);
  same("left behind", leftovers(at), []);
});

await test("the TypeScript goes on from the binary's cache, and the binary from the TypeScript's", async () => {
  const at = setUp();
  ended(await run(at));
  const typescript = path.join(at.home, "typescript");
  const made = spawnSync("sh", [path.join(HERE, "package.sh").replaceAll("\\", "/")], { env: { ...process.env, ONENOTE_CLI_PACKAGE_ROOT: path.join(typescript).replaceAll("\\", "/") }, encoding: "utf8" });
  if (made.status !== 0) throw new Error(made.stderr);
  const bun = (...args) => run(at, ["bun", path.join(typescript, "src", "index.ts"), ...args]);
  ended(await bun("notebooks", "list"));
  same("requests for a token", state.logins, ["refresh_token"]);
  // Let the access token expire: now the TypeScript trades in the refresh
  // token the binary has saved, then the binary the TypeScript's.
  for (const command of [() => bun("notebooks", "list"), () => run(at)]) {
    const cache = at.read();
    for (const token of Object.values(cache.AccessToken)) token.expires_on = "1700000000";
    fs.writeFileSync(at.cache, JSON.stringify(cache));
    ended(await command());
  }
  same("requests for a token", state.logins, Array(3).fill("refresh_token"));
  same("Graph's answers", state.graph, Array(4).fill(true));
  same("the refresh token kept", secrets(at.read()), [state.good]);
});

await test("what another program writes during the refresh stays", async () => {
  const at = setUp({
    before: () => {
      const cache = at.read();
      cache.RefreshToken["another-login.windows.net-refreshtoken-x----"] = { home_account_id: "another", environment: "login.windows.net", credential_type: "RefreshToken", client_id: "x", secret: "parity-rt-another" };
      fs.writeFileSync(at.cache, JSON.stringify(cache));
    },
  });
  ended(await run(at));
  same("the refresh tokens kept", secrets(at.read()), [state.good, "parity-rt-another"]);
});

await test("a cache that is damaged during the refresh is made good", async () => {
  const at = setUp({ before: () => fs.writeFileSync(at.cache, '{"Account":{') });
  ended(await run(at));
  same("the refresh token kept", secrets(at.read()), [state.good]);
});

await test("auth logout during the refresh waits for it, and signs out", async () => {
  let logout;
  const at = setUp({ before: async () => { logout = run(at, [binary, "auth", "logout"]); await pause(300); } });
  ended(await run(at));
  ended(await logout);
  same("the refresh tokens kept", secrets(at.read()), []);
});

await test("a cache that is removed during the refresh stays away", async () => {
  const at = setUp({ before: () => fs.unlinkSync(at.cache) });
  ended(await run(at));
  same("the cache is there", fs.existsSync(at.cache), false);
  same("left behind", leftovers(at), []);
});

await test("a save that fails is said, and the command goes on without asking again", async () => {
  // The new file is taken away, so it cannot be put in place.
  const at = setUp({ before: () => fs.unlinkSync(`${at.cache}.new`) });
  const before = fs.readFileSync(at.cache, "utf8");
  const result = await run(at);
  ended(result);
  if (!/could not be saved/.test(result.output) || /HANDED BACK/.test(result.output)) throw new Error(result.output);
  same("the cache is as it was", fs.readFileSync(at.cache, "utf8") === before, true);
  same("requests for a token", state.logins, ["refresh_token"]);
}, windows && "an open file cannot be removed there");

for (const signal of ["SIGINT", "SIGTERM", "SIGHUP"]) {
  await test(`${signal} between the answer and the file waits until the token is saved`, async () => {
    let child;
    const at = setUp({ between: async () => { await pause(300); child.kill(signal); await pause(300); } });
    const started = start(at);
    child = started.child;
    ended(await started.done, signal);
    same("the refresh token kept", secrets(at.read()), [state.good]);
    same("left behind", leftovers(at), []);
  }, windows && "no signals there");
}

await test("a command killed before the answer leaves the cache whole, and the next one works", async () => {
  let child;
  const at = setUp({ before: async () => { child.kill("SIGKILL"); await pause(200); } });
  const before = fs.readFileSync(at.cache, "utf8");
  const started = start(at);
  child = started.child;
  await started.done;
  same("the cache is as it was", fs.readFileSync(at.cache, "utf8") === before, true);
  // The service had not replaced the token yet.
  Object.assign(state, { good: "parity-rt-alice", before: undefined });
  ended(await run(at));
  same("the refresh token kept", secrets(at.read()), [state.good]);
  same("left behind", leftovers(at), []);
});

/** Handed back to the JavaScript, with nothing asked and nothing changed. */
async function untouched(at, command) {
  const before = fs.readFileSync(at.cache, "utf8");
  const result = await run(at, command);
  ended(result);
  if (!result.output.startsWith('HANDED BACK')) throw new Error(result.output);
  same("requests for a token", state.logins, []);
  same("the cache is as it was", fs.readFileSync(at.cache, "utf8") === before, true);
  same("left behind", leftovers(at), []);
}
await test("a full disk is found out before anything is asked", async () => {
  // No file may grow beyond 16 KB; the write fails as on a full disk. (The
  // JavaScript writes nothing.)
  await untouched(setUp(), ["sh", "-c", `trap '' XFSZ; ulimit -f 32; exec "$@"`, "sh", binary, "notebooks", "list"]);
}, windows && "no limit to set there");
await test("a cache that cannot be written is found out before anything is asked", async () => {
  const at = setUp();
  fs.chmodSync(at.cache, 0o444);
  await untouched(at);
  fs.chmodSync(at.cache, 0o644);
}, process.getuid?.() === 0 && "root may write everything");
await test("a directory that cannot be written is found out before anything is asked", async () => {
  const at = setUp();
  fs.chmodSync(path.dirname(at.cache), 0o555);
  await untouched(at);
  fs.chmodSync(path.dirname(at.cache), 0o755);
}, windows ? "a mode does not keep files out there" : process.getuid?.() === 0 && "root may write everything");
await test("a cache with a second name is left to the JavaScript", async () => {
  const at = setUp();
  fs.linkSync(at.cache, path.join(at.home, "second"));
  await untouched(at);
}, windows && "not looked for there");

server.close();
server.closeAllConnections();
fs.rmSync(base, { recursive: true, force: true });
console.log(failed ? `${failed} of ${count} sign-in test(s) failed` : `all ${count} sign-in test(s) passed`);
process.exit(failed ? 1 : 0);
