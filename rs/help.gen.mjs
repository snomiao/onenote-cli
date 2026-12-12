#!/usr/bin/env node
// Writes rs/src/help/*.txt: the help yargs prints for each command the
// binary answers (rs/src/commands.rs), which it prints again above an error.
//
//   node rs/help.gen.mjs           # rewrite them from `bun src/index.ts <command> --help`
//   node rs/help.gen.mjs --check   # fail if they differ from what the TypeScript prints
//
// Run from anywhere, after `bun install`. The help is taken as yargs writes it
// to a pipe (80 columns) in English, in a throwaway home directory.

import { spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.dirname(HERE);
const OUT = path.join(HERE, "src", "help");
const COMMANDS = {
  ls: ["ls"],
  "notebooks-list": ["notebooks", "list"],
  "notebooks-get": ["notebooks", "get"],
  "sections-list": ["sections", "list"],
  "sections-get": ["sections", "get"],
  "section-groups-list": ["section-groups", "list"],
  "pages-list": ["pages", "list"],
  "pages-get": ["pages", "get"],
};

const check = process.argv.includes("--check");
const home = fs.mkdtempSync(path.join(os.tmpdir(), "onenote-help-"));
const env = { PATH: process.env.PATH, HOME: home, USERPROFILE: home, CI: "1" };
if (process.platform === "win32") for (const name of ["SystemRoot", "TEMP", "TMP", "APPDATA", "LOCALAPPDATA"]) if (process.env[name]) env[name] = process.env[name];
let stale = 0;
try {
  for (const [name, words] of Object.entries(COMMANDS)) {
    const run = spawnSync("bun", [path.join(ROOT, "src", "index.ts"), ...words, "--help"], { cwd: home, env, encoding: "utf8" });
    if (run.status !== 0 || run.stderr) throw new Error(`${words.join(" ")} --help: exit ${run.status}\n${run.stderr}`);
    const file = path.join(OUT, `${name}.txt`);
    if (check) {
      const kept = fs.existsSync(file) ? fs.readFileSync(file, "utf8") : null;
      if (kept !== run.stdout) {
        console.error(`rs/src/help/${name}.txt is not what \`onenote ${words.join(" ")} --help\` prints`);
        stale++;
      }
    } else {
      fs.mkdirSync(OUT, { recursive: true });
      fs.writeFileSync(file, run.stdout);
    }
  }
} finally {
  fs.rmSync(home, { recursive: true, force: true });
}
if (stale) {
  console.error("run `node rs/help.gen.mjs` and commit the result");
  process.exit(1);
}
