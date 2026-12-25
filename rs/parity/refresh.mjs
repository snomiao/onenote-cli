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
    if (state.device && !asked.grant_type) return json(200, { device_code: "parity-dc-1", message: "type the code in", interval: 1, expires_in: 60 });
    const wanted = state.device ? asked.device_code === "parity-dc-1" : asked.refresh_token === state.good;
    if (!wanted) return json(400, { error: "invalid_grant", error_description: "used before" });
    state.good = `parity-rt-${++state.n}`;
    const answer = JSON.stringify({ token_type: "Bearer", scope: SCOPES, expires_in: 3600, ext_expires_in: 3600, access_token: state.noToken ? undefined : `parity-at-${state.n}`, refresh_token: state.good, id_token: `${b64url({ alg: "none" })}.${b64url(ALICE)}.parity-signature`, client_info: b64url({ uid: ALICE.oid, utid: ALICE.tid }) });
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

/** The TypeScript itself, in a package of its own. */
function typescript(at) {
  const root = path.join(at.home, "typescript");
  const made = spawnSync("sh", [path.join(HERE, "package.sh").replaceAll("\\", "/")], { env: { ...process.env, ONENOTE_CLI_PACKAGE_ROOT: root.replaceAll("\\", "/") }, encoding: "utf8" });
  if (made.status !== 0) throw new Error(made.stderr);
  return (...args) => run(at, ["bun", path.join(root, "src", "index.ts"), ...args]);
}

await test("the TypeScript goes on from the binary's cache, and the binary from the TypeScript's", async () => {
  const at = setUp();
  ended(await run(at));
  const bun = typescript(at);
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

/** Signs bob in while alice's token is refreshed, and changes his account. */
const bobJoins = (at, change) => () => {
  const other = path.join(at().home, "bob-rustify-parity-");
  const made = spawnSync(process.execPath, [path.join(HERE, "auth.mjs"), other, "bob"], { encoding: "utf8" });
  if (made.status !== 0) throw new Error(made.stderr);
  const bob = JSON.parse(fs.readFileSync(path.join(other, ".onenote-cli", "msal-cache.json"), "utf8"));
  const [[key, account]] = Object.entries(bob.Account);
  change(account);
  const cache = at().read();
  cache.Account[key] = account;
  Object.assign(cache.RefreshToken, bob.RefreshToken);
  fs.writeFileSync(at().cache, JSON.stringify(cache));
};
for (const [what, change] of [
  ["in MSAL's old format", (account) => delete account.tenantProfiles],
  ["with a field the binary does not know", (account) => (account.tenantProfiles[0] = JSON.stringify({ ...JSON.parse(account.tenantProfiles[0]), loginHint: "x" }))],
]) {
  await test(`an account ${what} that signs in during the refresh stays`, async () => {
    const at = setUp({ before: bobJoins(() => at, change) });
    const result = await run(at);
    ended(result);
    if (/HANDED BACK|could not/.test(result.output)) throw new Error(result.output);
    const cache = at.read();
    same("the refresh tokens kept", secrets(cache), [state.good, "parity-rt-bob"]);
    const bob = Object.values(cache.Account).find((account) => account.username === "bob@outlook.example");
    same("accounts", Object.keys(cache.Account).length, 2);
    if (what.includes("field") && !bob.tenantProfiles[0].includes('"loginHint":"x"')) throw new Error("the field is gone");
  });
}

await test("what cannot be merged is not written over, and that is said", async () => {
  const strange = '{"Account":[],"RefreshToken":["parity-rt-somebody"]}';
  const at = setUp({ before: () => fs.writeFileSync(at.cache, strange) });
  const result = await run(at);
  ended(result);
  if (!/could not be saved/.test(result.output) || /HANDED BACK/.test(result.output)) throw new Error(result.output);
  same("the cache", fs.readFileSync(at.cache, "utf8"), strange);
  same("requests for a token", state.logins, ["refresh_token"]);
  same("left behind", leftovers(at), []);
});

await test("an answer without an access token ends the command, and the new refresh token is kept", async () => {
  const at = setUp({ noToken: true });
  const result = await run(at);
  ended(result, 1);
  if (!/gave no access token/.test(result.output) || /HANDED BACK/.test(result.output)) throw new Error(result.output);
  same("requests for a token", state.logins, ["refresh_token"]);
  same("the refresh token kept", secrets(at.read()), [state.good]);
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

await test("auth logout --all does not wait for a refresh, which then brings nothing back", async () => {
  let waited;
  const at = setUp({
    before: async () => {
      const from = Date.now();
      const result = await run(at, [binary, "auth", "logout", "--all"]);
      waited = Date.now() - from;
      ended(result);
      if (!/Logged out all accounts/.test(result.output)) throw new Error(result.output);
      await pause(2000 - Math.min(waited, 2000));
    },
  });
  ended(await run(at));
  if (!(waited < 2000)) throw new Error(`it took ${waited} ms`);
  same("the cache is there", fs.existsSync(at.cache), false);
  same("left behind", leftovers(at), []);
});

await test("auth logout goes to the JavaScript when a refresh does not come to an end", async () => {
  let logout;
  const at = setUp({ before: async () => { logout = await run(at, [binary, "auth", "logout"]); } });
  ended(await run(at));
  ended(logout);
  if (!logout.output.startsWith("HANDED BACK")) throw new Error(logout.output);
  same("the refresh token kept", secrets(at.read()), [state.good]);
});

await test("a command that waits long for another's refresh says so", async () => {
  let second;
  const at = setUp({ before: async () => { second = run(at); await pause(4500); } });
  ended(await run(at));
  second = await second;
  ended(second);
  if (!second.output.startsWith('Waiting for another onenote command')) throw new Error(second.output);
  same("requests for a token", state.logins, ["refresh_token"]);
});

/** What a command leaves that is killed when the new file is filled:
 * alice's tokens, which came `age` seconds ago. */
function killed(at, { secret = "parity-rt-2", cut = 0, age = 50 } = {}) {
  const cache = at.read();
  Object.values(cache.RefreshToken)[0].secret = secret;
  Object.values(cache.AccessToken)[0].cached_at = `${Math.round(Date.now() / 1000) - age}`;
  const text = JSON.stringify(cache);
  fs.writeFileSync(`${at.cache}.new`, text.slice(0, text.length - cut) + " ".repeat(500));
}
/** Changes the cache, as another program does. */
function change(at, how) {
  const cache = at.read();
  how(cache);
  fs.writeFileSync(at.cache, JSON.stringify(cache));
}
await test("a new refresh token that a killed command left in the new file is used", async () => {
  const at = setUp({ n: 2, good: "parity-rt-2" });
  killed(at);
  ended(await run(at));
  same("requests for a token", state.logins, ["refresh_token"]);
  same("the refresh token kept", secrets(at.read()), ["parity-rt-3"]);
  same("left behind", leftovers(at), []);
});
const HOUR_AGO = `${Math.round(Date.now() / 1000) - 3600}`;
for (const [what, how] of [["cut off", { cut: 5 }], ["older than the cache", { age: 7200 }]]) {
  await test(`a new file that is ${what} is not used`, async () => {
    const at = setUp();
    killed(at, how);
    change(at, (cache) => (Object.values(cache.AccessToken)[0].cached_at = HOUR_AGO));
    ended(await run(at));
    same("the refresh token kept", secrets(at.read()), ["parity-rt-2"]);
    same("left behind", leftovers(at), []);
  });
}
await test("a new file is used for its own account when somebody else has signed in since", async () => {
  const at = setUp({ n: 2, good: "parity-rt-2" });
  killed(at);
  bobJoins(() => at, () => {})();
  ended(await run(at));
  same("requests for a token", state.logins, ["refresh_token"]);
  same("the refresh tokens kept", secrets(at.read()), ["parity-rt-3", "parity-rt-bob"]);
  same("left behind", leftovers(at), []);
});
await test("a new file does not bring back who has signed out since", async () => {
  const at = setUp({ sign: "config,alice-expired,bob" });
  killed(at);
  // As the TypeScript's `auth logout alice@contoso.example` leaves it.
  change(at, (cache) => {
    for (const section of ["Account", "AccessToken", "RefreshToken", "IdToken"]) for (const key of Object.keys(cache[section])) if (key.startsWith("aaaaaaaa-")) delete cache[section][key];
  });
  ended(await run(at, [binary, "auth", "logout", "carol@contoso.example"]));
  same("the refresh tokens kept", secrets(at.read()), ["parity-rt-bob"]);
  same("left behind", leftovers(at), []);
});
await test("a new file replaces a cache that is damaged", async () => {
  const at = setUp({ n: 2, good: "parity-rt-2" });
  killed(at);
  fs.writeFileSync(at.cache, fs.readFileSync(at.cache, "utf8").slice(0, 300));
  ended(await run(at));
  same("the refresh token kept", secrets(at.read()), ["parity-rt-3"]);
  same("left behind", leftovers(at), []);
});
for (const [what, clear] of [["without a cache", (at) => fs.unlinkSync(at.cache)], ["with nobody in the cache", (at) => fs.writeFileSync(at.cache, '{"Account":{},"IdToken":{},"AccessToken":{},"RefreshToken":{},"AppMetadata":{}}')]]) {
  for (const words of [["auth", "logout"], ["auth", "logout", "alice@contoso.example"], ["notebooks", "list"]]) {
    await test(`${words.slice(0, 3).join(" ")} removes a new file that was left, ${what}`, async () => {
      const at = setUp();
      killed(at);
      clear(at);
      const result = await run(at, [binary, ...words]);
      ended(result);
      if (!/Already logged out|not found|HANDED BACK/.test(result.output)) throw new Error(result.output);
      same("left behind", leftovers(at), []);
      same("requests for a token", state.logins, []);
    });
  }
  for (const words of [["auth", "logout"], ["auth", "logout", "--all"]]) {
    await test(`so does the TypeScript's ${words.join(" ")}, ${what}`, async () => {
      const at = setUp();
      killed(at);
      clear(at);
      ended(await typescript(at)(...words));
      same("left behind", leftovers(at), []);
    });
  }
}
for (const cache of ["with the cache", "without a cache"]) {
  await test(`auth logout --all removes a new file that was left, ${cache}`, async () => {
    const at = setUp();
    killed(at);
    if (cache === "without a cache") fs.unlinkSync(at.cache);
    const result = await run(at, [binary, "auth", "logout", "--all"]);
    ended(result);
    if (!result.output.startsWith(cache === "with the cache" ? "Logged out all accounts." : "Already logged out")) throw new Error(result.output);
    same("the cache is there", fs.existsSync(at.cache), false);
    same("left behind", leftovers(at), []);
  });
}

await test("a sign-in with a code is saved when every account was signed out in the meantime", async () => {
  const at = setUp({ device: true, before: () => fs.unlinkSync(at.cache) });
  const result = await run(at);
  ended(result);
  if (!result.output.startsWith("type the code in\n") || /could not/.test(result.output)) throw new Error(result.output);
  same("requests for a token", state.logins, ["refresh_token", "devicecode", "device_code"]);
  same("the refresh token kept", secrets(at.read()), [state.good]);
  same("left behind", leftovers(at), []);
  if (!windows) same("mode", (fs.statSync(at.cache).mode & 0o777).toString(8), "600");
  // The next command, and the TypeScript, go on from it.
  ended(await run(at));
  ended(await typescript(at)("notebooks", "list"));
  same("requests for a token", state.logins.length, 3);
});

await test("a sign-in with a code is used although it cannot be saved", async () => {
  const at = setUp({ device: true, before: () => { fs.unlinkSync(at.cache); fs.mkdirSync(at.cache); } });
  const result = await run(at);
  ended(result);
  if (!/could not be saved/.test(result.output) || /HANDED BACK/.test(result.output)) throw new Error(result.output);
  same("Graph's answers", state.graph, [true]);
});

for (const [name, file, call, stand, real] of [
  ["ONENOTE_LOGIN_BASE", "login-base.ts", "loginBase", "/login", "https://login.microsoftonline.com"],
  ["ONENOTE_GRAPH_BASE", "graph-base.ts", "graphBase", "/v1.0", "https://graph.microsoft.com/v1.0"],
]) {
  await test(`${name} from a .env file counts only in a parity run`, async () => {
    // Only the address is asked for: nothing is sent. (That the binary goes
    // by the home directory too is a unit test: rs/src/auth.rs.)
    const at = setUp();
    fs.writeFileSync(path.join(at.home, ".env"), `${name}=http://127.0.0.1:${port}${stand}\n`);
    const script = path.join(at.home, "ask.ts");
    fs.writeFileSync(script, `import { ${call} } from ${JSON.stringify(path.join(HERE, "..", "..", "src", file))};\nconsole.log(${call}());\n`);
    const asked = (home) => {
      const env = { ...environment(at), HOME: home, USERPROFILE: home };
      delete env[name];
      return spawnSync("bun", [script], { cwd: at.home, env, encoding: "utf8" }).stdout.trim();
    };
    same("in a parity run", asked(at.home), `http://127.0.0.1:${port}${stand}`);
    same("elsewhere", asked(os.tmpdir()), real);
  });
}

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

await test("a cache that can be written but not replaced is written into", async () => {
  // The directory is closed while the service answers.
  const at = setUp({ before: () => fs.chmodSync(path.dirname(at.cache), 0o555) });
  fs.writeFileSync(path.join(path.dirname(at.cache), ".keep"), "");
  const result = await run(at);
  fs.chmodSync(path.dirname(at.cache), 0o755);
  ended(result);
  if (/could not be saved|HANDED BACK/.test(result.output)) throw new Error(result.output);
  same("the refresh token kept", secrets(at.read()), [state.good]);
  // It could not be removed, but there is nothing in it.
  same("left behind", leftovers(at).map((name) => fs.readFileSync(path.join(path.dirname(at.cache), name), "utf8")), [""]);
  // Nor is it in the way of the next refresh.
  change(at, (cache) => Object.values(cache.AccessToken).forEach((token) => (token.expires_on = "1700000000")));
  state.before = undefined;
  ended(await run(at));
  same("the refresh token kept", secrets(at.read()), [state.good]);
  same("left behind", leftovers(at), []);
}, windows ? "a mode does not keep files out there" : process.getuid?.() === 0 && "root may write everything");

// A single file of the host's in a container is such a mount. Only where a
// machine of its own runs this: it takes root.
await test("a cache that is a mount of its own is written into", async () => {
  const at = setUp();
  const outside = path.join(at.home, "outside.json");
  fs.copyFileSync(at.cache, outside);
  const root = (...words) => {
    const { status, stderr } = spawnSync("sudo", ["-n", ...words], { encoding: "utf8" });
    if (status !== 0) throw new Error(`${words[0]}: ${stderr}`);
  };
  root("mount", "--bind", outside, at.cache);
  try {
    ended(await run(at));
    const result = await run(at, [binary, "auth", "logout"]);
    ended(result);
    if (!result.output.startsWith("Logged out alice@contoso.example.")) throw new Error(result.output);
  } finally {
    root("umount", at.cache);
  }
  same("requests for a token", state.logins, ["refresh_token"]);
  same("the refresh tokens in the mounted file", secrets(JSON.parse(fs.readFileSync(outside, "utf8"))), []);
  same("left behind", leftovers(at), []);
}, !(process.platform === "linux" && process.env.GITHUB_ACTIONS === "true") && "only in CI, on Linux");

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

/** Nothing asked and nothing changed: handed back to the JavaScript where
 * that can write the file, otherwise an error, as the JavaScript would trade
 * the token in and lose the new one. */
async function untouched(at, { command, handedBack = false } = {}) {
  const before = fs.readFileSync(at.cache, "utf8");
  const result = await run(at, command);
  ended(result, handedBack ? 0 : 1);
  if (handedBack ? !result.output.startsWith("HANDED BACK") : !/cannot be saved: /.test(result.output) || /HANDED BACK/.test(result.output)) throw new Error(result.output);
  same("requests for a token", state.logins, []);
  same("the cache is as it was", fs.readFileSync(at.cache, "utf8") === before, true);
  same("left behind", leftovers(at), []);
}
await test("a full disk is found out before anything is asked", async () => {
  // No file may grow beyond 16 KB; the write fails as on a full disk.
  for (const words of [["notebooks", "list"], ["auth", "logout"]]) await untouched(setUp(), { command: ["sh", "-c", `trap '' XFSZ; ulimit -f 32; exec "$@"`, "sh", binary, ...words] });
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
  // With a `.keep` there the TypeScript can write into the cache itself, and
  // does.
  fs.writeFileSync(path.join(path.dirname(at.cache), ".keep"), "");
  fs.chmodSync(path.dirname(at.cache), 0o555);
  await untouched(at, { handedBack: true });
  ended(await typescript(at)("notebooks", "list"));
  same("the refresh token kept", secrets(at.read()), [state.good]);
  fs.chmodSync(path.dirname(at.cache), 0o755);
}, windows ? "a mode does not keep files out there" : process.getuid?.() === 0 && "root may write everything");
await test("a cache with a second name is left to the JavaScript", async () => {
  const at = setUp();
  fs.linkSync(at.cache, path.join(at.home, "second"));
  await untouched(at, { handedBack: true });
}, windows && "not looked for there");

server.close();
server.closeAllConnections();
fs.rmSync(base, { recursive: true, force: true });
console.log(failed ? `${failed} of ${count} sign-in test(s) failed` : `all ${count} sign-in test(s) passed`);
process.exit(failed ? 1 : 0);
