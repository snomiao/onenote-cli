#!/usr/bin/env node
// Runs one command against a stand-in for Microsoft Graph.
//
//   node rs/parity/graph.mjs <command> [args...]
//
// Starts an HTTP server on 127.0.0.1, on a free port, runs the command with
// ONENOTE_GRAPH_BASE=http://127.0.0.1:<port>/v1.0 (src/graph-base.ts and
// rs/src/graph.rs take that variable in this form only), and afterwards
// writes down every request the server received, so that a parity case can
// compare what each implementation asked for and not only what it printed.
// The TypeScript side of a case and the JavaScript the binary hands back to
// both see the variable, through the environment.
//
// What the server answers comes from the file ONENOTE_PARITY_GRAPH names
// (rs/parity/graph/<name>.json, written by rs/parity-graph.gen.mjs):
//
//   { "extends": "contoso", "GET /v1.0/me/onenote/notebooks": [<reply>, ...], ... }
//
// keyed by the method and the request target exactly as it arrived. The
// replies of a key are given in turn; the last one repeats. A reply is
//   { "status": 200, "headers": { ... }, "json": <value> }   JSON
//   { "status": 200, "headers": { ... }, "body": "<text>" }  any text
//   { "headers": { ... }, "base64": "<bytes>" }               any bytes
//   { "drop": true }                                          no answer: the
//                                                             connection is closed
//   { "cut": true, ... }                                      half of the body,
//                                                             then the same
//   { "delay": 500, ... }                                     the same, so many
//                                                             milliseconds later
// with 200 when "status" is left out. A request no key matches gets 404 and
// a Graph error saying so; on the sign-in service it is refused with 400, a
// refresh token as `invalid_grant`.
//
// The log (ONENOTE_PARITY_GRAPH_LOG, one line per request, in the order they
// arrived) has the method, the target, the Content-Type and the
// Authorization header. A token is written down only when it is one of the
// cases' made-up ones (`Bearer parity-…`); any other is replaced by its
// length, so a real token can never end up in a log.
//
// The same server stands in for Microsoft's sign-in service: the command also
// gets ONENOTE_LOGIN_BASE=http://127.0.0.1:<port>/login (src/login-base.ts and
// rs/src/login.rs), so that no request for a token can leave this machine.
// Those requests are form posts. Their key is the method, the address without
// its `client-request-id`, and the grant and what is traded in for it, if any:
//
//   POST /login/common/oauth2/v2.0/token refresh_token=parity-rt-alice
//   POST /login/common/oauth2/v2.0/token device_code=parity-dc-1
//   POST /login/common/oauth2/v2.0/devicecode
//
// so a refresh token that was replaced can have another answer than the new
// one, or none. The log has the whole form, every field on a line of its own
// and in the order it was sent, with what is made up anew on every run (a
// GUID) written as <guid>, and a token only if it is one of the cases' own.
// A reply may also have
//   { "claims": { ... }, "json": { ... } }   an ID token with those claims is
//                                            put into the JSON (made here, as
//                                            a file with a token in it would
//                                            be taken for a leaked secret)
//
// Nothing here may see a real home directory: the command runs only when
// HOME (USERPROFILE on Windows) is inside a parity run's directory, where
// the cases put a made-up token cache (rs/parity/auth.mjs).

import { spawn } from "node:child_process";
import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";

const [program, ...programArgs] = process.argv.slice(2);
if (!program) {
  console.error("usage: graph.mjs <command> [args...]");
  process.exit(2);
}

const home = process.platform === "win32" ? process.env.USERPROFILE : process.env.HOME;
if (!home || !/rustify-parity-/.test(home)) {
  console.error(`graph.mjs: the home directory (${home ?? "unset"}) is not a parity run's; refusing to run`);
  process.exit(97);
}

const scenarioFile = process.env.ONENOTE_PARITY_GRAPH;
/** A file's answers, over those of the file beside it that it extends. */
const read = (file) => {
  const { extends: base, ...routes } = JSON.parse(fs.readFileSync(file, "utf8"));
  return base ? { ...read(path.join(path.dirname(file), `${base}.json`)), ...routes } : routes;
};
const routes = scenarioFile ? read(scenarioFile) : {};
const used = new Map();
const logFile = process.env.ONENOTE_PARITY_GRAPH_LOG;
const lines = [];

/** The Authorization header as it may be written down. */
function shown(value) {
  if (value === undefined) return "(none)";
  return /^Bearer parity-[a-z0-9-]{1,40}$/.test(value) ? value : `(not a parity token, ${value.length} characters)`;
}

const b64url = (value) => Buffer.from(JSON.stringify(value)).toString("base64url");
const idToken = (claims) => `${b64url({ typ: "JWT", alg: "none" })}.${b64url(claims)}.parity-signature`;
const GUID = /[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}/g;
const SECRETS = ["refresh_token", "device_code", "code"];

const secret = (body) => SECRETS.some((name) => body.includes(`&${name}=`));

/** A request to the sign-in service: its key, and its lines in the log. */
function signIn(req, body) {
  const [address, query = ""] = req.url.split("?");
  const fields = body.split("&").filter(Boolean).map((field) => field.split(/=(.*)/s).slice(0, 2));
  const traded = fields.find(([name]) => SECRETS.includes(name));
  const lines = fields.map(([name, value = ""]) => {
    if (SECRETS.includes(name) && !/^(parity-[a-z0-9-]{1,40}|undefined)$/.test(value)) return `  ${name}=(not a parity token, ${value.length} characters)`;
    // The client id is the cases' own; every other GUID is a new one each time.
    return `  ${name}=${name === "client_id" ? value : value.replace(GUID, "<guid>")}`;
  });
  const headers = ["content-type", "content-length", "x-anchormailbox"].map((name) => `${name}: ${req.headers[name] ?? "(none)"}`);
  return {
    key: `${req.method} ${address}${traded ? ` ${traded.join("=")}` : ""}`,
    line: [`${req.method} ${address}${query ? `?${query.replace(GUID, "<guid>")}` : ""}\t${headers.join("\t")}`, ...lines].join("\n"),
  };
}

const server = http.createServer((req, res) => {
  const chunks = [];
  req.on("data", (chunk) => chunks.push(chunk));
  req.on("end", () => {
    const asked = Buffer.concat(chunks).toString("utf8");
    const login = req.url.startsWith("/login/") ? signIn(req, asked) : undefined;
    const key = login?.key ?? `${req.method} ${req.url}`;
    if (login) lines.push(login.line);
    else lines.push([key, `content-type: ${req.headers["content-type"] ?? "(none)"}`, `authorization: ${shown(req.headers.authorization)}`, ...(asked ? [`body: ${asked}`] : [])].join("\t"));
    const replies = routes[key];
    if (!replies && login) {
      // A refresh token or a code that is not (or no longer) good.
      const [error, code] = secret(asked) ? ["invalid_grant", 70000] : ["unauthorized_client", 700016];
      res.writeHead(400, { "content-type": "application/json" });
      res.end(JSON.stringify({ error, error_description: `AADSTS${code}: The stand-in has no answer for ${key}`, error_codes: [code], timestamp: "2026-03-08 09:05:07Z", trace_id: "trace", correlation_id: "correlation" }));
      return;
    }
    if (!replies) {
      res.writeHead(404, { "content-type": "application/json" });
      res.end(JSON.stringify({ error: { code: "itemNotFound", message: `The stand-in has no answer for ${key}` } }));
      return;
    }
    const turn = used.get(key) ?? 0;
    used.set(key, turn + 1);
    const reply = replies[Math.min(turn, replies.length - 1)];
    if (reply.drop) {
      setTimeout(() => req.socket.destroy(), reply.delay ?? 0);
      return;
    }
    if (reply.claims) reply.json = { ...reply.json, id_token: idToken(reply.claims) };
    if (reply.cut) {
      const text = JSON.stringify(reply.json);
      res.writeHead(reply.status ?? 200, { "content-type": "application/json", "content-length": text.length, ...reply.headers });
      res.write(text.slice(0, text.length / 2), () => setTimeout(() => req.socket.destroy(), 50));
      return;
    }
    const headers = { ...(reply.json !== undefined ? { "content-type": "application/json" } : {}), ...reply.headers };
    const body = reply.json !== undefined ? JSON.stringify(reply.json) : reply.base64 !== undefined ? Buffer.from(reply.base64, "base64") : (reply.body ?? "");
    const send = () => {
      res.writeHead(reply.status ?? 200, headers);
      res.end(body);
    };
    if (reply.delay) setTimeout(send, reply.delay);
    else send();
  });
});

// Nor may anything open a browser: in the place of the program that would is
// one that writes down what it was asked to open (in ~/opened). There is none
// for Windows, where a case must not come as far as that.
const pathName = Object.keys(process.env).find((name) => name.toUpperCase() === "PATH") ?? "PATH";

server.listen(0, "127.0.0.1", () => {
  const { port } = server.address();
  const child = spawn(program, programArgs, {
    stdio: "inherit",
    env: { ...process.env, [pathName]: `${path.join(import.meta.dirname, "bin")}${path.delimiter}${process.env[pathName] ?? ""}`, ONENOTE_GRAPH_BASE: `http://127.0.0.1:${port}/v1.0`, ONENOTE_LOGIN_BASE: process.env.ONENOTE_LOGIN_BASE ?? `http://127.0.0.1:${port}/login` },
  });
  const finish = (code) => {
    if (logFile) fs.writeFileSync(logFile, lines.length ? `${lines.join("\n")}\n` : "(no requests)\n");
    process.exit(code);
  };
  child.on("error", (error) => {
    console.error(`graph.mjs: could not run ${program}: ${error.message}`);
    finish(127);
  });
  child.on("exit", (code, signal) => finish(code ?? 128 + (os.constants.signals[signal] ?? 0)));
});
