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
//   { "GET /v1.0/me/onenote/notebooks": [<reply>, ...], ... }
//
// keyed by the method and the request target exactly as it arrived. The
// replies of a key are given in turn; the last one repeats. A reply is
//   { "status": 200, "headers": { ... }, "json": <value> }   JSON
//   { "status": 200, "headers": { ... }, "body": "<text>" }  any text
//   { "drop": true }                                          no answer: the
//                                                             connection is closed
// with 200 when "status" is left out. A request no key matches gets 404 and
// a Graph error saying so.
//
// The log (ONENOTE_PARITY_GRAPH_LOG, one line per request, in the order they
// arrived) has the method, the target, the Content-Type and the
// Authorization header. A token is written down only when it is one of the
// cases' made-up ones (`Bearer parity-…`); any other is replaced by its
// length, so a real token can never end up in a log.
//
// Nothing here may see a real home directory: the command runs only when
// HOME (USERPROFILE on Windows) is inside a parity run's directory, where
// the cases put a made-up token cache (rs/parity/auth.mjs).

import { spawn } from "node:child_process";
import fs from "node:fs";
import http from "node:http";
import os from "node:os";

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
const routes = scenarioFile ? JSON.parse(fs.readFileSync(scenarioFile, "utf8")) : {};
const used = new Map();
const logFile = process.env.ONENOTE_PARITY_GRAPH_LOG;
const lines = [];

/** The Authorization header as it may be written down. */
function shown(value) {
  if (value === undefined) return "(none)";
  return /^Bearer parity-[a-z0-9-]{1,40}$/.test(value) ? value : `(not a parity token, ${value.length} characters)`;
}

const server = http.createServer((req, res) => {
  const chunks = [];
  req.on("data", (chunk) => chunks.push(chunk));
  req.on("end", () => {
    const body = Buffer.concat(chunks).toString("utf8");
    const key = `${req.method} ${req.url}`;
    lines.push([key, `content-type: ${req.headers["content-type"] ?? "(none)"}`, `authorization: ${shown(req.headers.authorization)}`, ...(body ? [`body: ${body}`] : [])].join("\t"));
    const replies = routes[key];
    if (!replies) {
      res.writeHead(404, { "content-type": "application/json" });
      res.end(JSON.stringify({ error: { code: "itemNotFound", message: `The stand-in has no answer for ${key}` } }));
      return;
    }
    const turn = used.get(key) ?? 0;
    used.set(key, turn + 1);
    const reply = replies[Math.min(turn, replies.length - 1)];
    if (reply.drop) {
      req.socket.destroy();
      return;
    }
    const headers = { ...(reply.json !== undefined ? { "content-type": "application/json" } : {}), ...reply.headers };
    res.writeHead(reply.status ?? 200, headers);
    res.end(reply.json !== undefined ? JSON.stringify(reply.json) : (reply.body ?? ""));
  });
});

server.listen(0, "127.0.0.1", () => {
  const { port } = server.address();
  const child = spawn(program, programArgs, {
    stdio: "inherit",
    env: { ...process.env, ONENOTE_GRAPH_BASE: `http://127.0.0.1:${port}/v1.0` },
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
