#!/usr/bin/env node
// Writes rs/src/help/: what yargs prints for src/index.ts, in every language
// yargs has. The binary prints it for `--help`, and again above an error
// (rs/src/help.rs).
//
//   node rs/help.gen.mjs           # rewrite the files from the TypeScript
//   node rs/help.gen.mjs --check   # fail if they differ from what it prints
//
// Run from anywhere, after `bun install`. The help is taken as yargs writes
// it 80 columns wide, by rs/parity/yargs.ts, which runs the TypeScript's own
// yargs.
//
//   lines.txt   every line that occurs in any help, once
//   index.txt   <language> TAB <command> TAB <numbers of its lines, from 0;
//               3-7 for 3 4 5 6 7>
//   says.txt    <language> TAB <which sentence> TAB <the sentence>, with
//               {got}, {need}, {names} and so on where values go and \n for
//               a line break

import { spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const OUT = path.join(HERE, "src", "help");

const home = fs.mkdtempSync(path.join(os.tmpdir(), "onenote-help-"));
const env = { PATH: process.env.PATH, HOME: home, USERPROFILE: home, CI: "1" };
if (process.platform === "win32") for (const name of ["SystemRoot", "TEMP", "TMP", "APPDATA", "LOCALAPPDATA"]) if (process.env[name]) env[name] = process.env[name];
let languages;
try {
  const file = path.join(home, "help.json");
  const run = spawnSync("bun", [path.join(HERE, "parity", "yargs.ts"), "help", file], { cwd: home, env, encoding: "utf8" });
  if (run.status !== 0 || run.stderr) throw new Error(`yargs.ts: exit ${run.status}\n${run.stderr}`);
  languages = JSON.parse(fs.readFileSync(file, "utf8"));
} finally {
  fs.rmSync(home, { recursive: true, force: true });
}

// A language yargs does not have ("") is answered in English.
if (JSON.stringify(languages[""]) !== JSON.stringify(languages.en)) throw new Error("yargs's own sentences and its en.json differ");
delete languages[""];

const numbers = new Map();
const numberOf = (line) => {
  if (!numbers.has(line)) numbers.set(line, numbers.size);
  return numbers.get(line);
};
const ranges = (list) => {
  const out = [];
  for (let i = 0; i < list.length; ) {
    let j = i;
    while (j + 1 < list.length && list[j + 1] === list[j] + 1) j++;
    out.push(j > i ? `${list[i]}-${list[j]}` : `${list[i]}`);
    i = j + 1;
  }
  return out.join(" ");
};
const index = [];
const says = [];
const places = {
  "not-enough-0": { 0: "{got}", 2: "{need}" },
  "not-enough-1": { 1: "{got}", 2: "{need}" },
  "missing-1": { content: "{names}" },
  "missing-2": { "notebook, name": "{names}" },
  "unknown-1": { UNKNOWN: "{names}" },
  "unknown-2": { "UNKNOWN, AGAIN": "{names}" },
  choices: { format: "{name}", '"GIVEN"': "{given}", '"md", "html"': "{choices}" },
};
// English first, so that its help stands in lines.txt as it is read.
for (const [language, { help, says: sentences }] of Object.entries(languages).sort(([a], [b]) => (b === "en") - (a === "en"))) {
  for (const [command, text] of Object.entries(help)) {
    if (/[\t\r]/.test(text)) throw new Error(`${language} ${command}: a tab or carriage return in the help`);
    index.push(`${language}\t${command}\t${ranges(text.split("\n").map(numberOf))}`);
  }
  for (const [which, sentence] of Object.entries(sentences)) {
    let text = sentence;
    for (const [value, place] of Object.entries(places[which])) {
      if (text.split(value).length !== 2) throw new Error(`${language} ${which}: ${value} is not once in ${sentence}`);
      text = text.replace(value, place);
    }
    says.push(`${language}\t${which}\t${text.replaceAll("\n", "\\n")}`);
  }
}
const files = { "lines.txt": [...numbers.keys()], "index.txt": index, "says.txt": says };

const check = process.argv.includes("--check");
fs.mkdirSync(OUT, { recursive: true });
let stale = 0;
for (const [name, lines] of Object.entries(files)) {
  const file = path.join(OUT, name);
  const text = `${lines.join("\n")}\n`;
  if (!check) fs.writeFileSync(file, text);
  else if (!fs.existsSync(file) || fs.readFileSync(file, "utf8") !== text) {
    console.error(`rs/src/help/${name} is not what the TypeScript's help is made of`);
    stale++;
  }
}
if (stale) {
  console.error("run `node rs/help.gen.mjs` and commit the result");
  process.exit(1);
}
