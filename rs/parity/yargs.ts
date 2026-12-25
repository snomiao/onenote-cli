#!/usr/bin/env bun
// The TypeScript's own yargs, in one process: what `onenote <arguments>`
// would come to, for many command lines, without running any command.
//
//   bun rs/parity/yargs.ts fuzz <file> <how many> [<seed>]
//     writes command lines made up from the words src/index.ts knows, each
//     with what yargs makes of it, for the test in rs/src/args.rs:
//       <arguments, JSON>\t<outcome, JSON>
//     The outcome is ["run", <command>, <values>], ["help", <help text>],
//     ["version"] or ["fail", <help text>, <what is printed after it>].
//   bun rs/parity/yargs.ts help <file>
//     writes, for rs/help.gen.mjs, the help of every command and yargs's
//     sentences in every language yargs has, as JSON.
//
// src/index.ts builds its yargs and runs it at once, so its text is taken
// apart here: what it imports from the package is replaced by nothing, every
// command's handler only notes that it was reached, and the chain becomes a
// function of the arguments. If src/index.ts is written another way one day,
// this stops with an error and does not pass over it.
import fs from "node:fs";
import path from "node:path";
import { pathToFileURL } from "node:url";

const ROOT = path.resolve(import.meta.dir, "../..");
const [mode, file, count = "20000", seed = "1"] = process.argv.slice(2);
if (!file || !["fuzz", "help"].includes(mode!)) throw new Error("usage: bun rs/parity/yargs.ts fuzz|help <file> [<how many> [<seed>]]");

const edit = (text: string, pattern: RegExp, by: string, times?: number) => {
  const found = [...text.matchAll(pattern)].length;
  if (!found || (times && found !== times)) throw new Error(`yargs.ts: src/index.ts has ${found} of ${pattern}, not ${times ?? "some"}`);
  return text.replace(pattern, by);
};
let source = fs.readFileSync(path.join(ROOT, "src/index.ts"), "utf8").replace(/\r\n/g, "\n");
// (updates.mjs has the version of the package, and imports nothing else.)
source = edit(source, /^(import .* from ")\.\.(\/updates\.mjs";)$/gm, `$1${ROOT.replaceAll("\\", "/")}$2`, 1);
source = edit(source, /^import .* from "\.\.?\/.*";$/gm, "");
source = edit(source, /^if \(!isUpgrade[\s\S]*?^}$/gm, "", 1);
source = edit(source, /^setLinkResolver[\s\S]*?^}\);$/gm, "", 1);
source = edit(source, /async \((argv|)\) => \{$/gm, "async (argv: any) => { if ((globalThis as any).__reached(argv)) return;");
source = edit(source, /^yargs\(hideBin\(process\.argv\)\)$/gm, "(globalThis as any).__run = (args: string[]) => yargs(args)", 1);

// yargs keeps the process.exit it finds when it is loaded.
class Exit extends Error {}
let code: number | undefined;
process.exit = ((c: number) => {
  code ??= c;
  throw new Exit();
}) as never;

// In node_modules, from where `yargs` is found as it is from src/.
const dir = fs.mkdtempSync(path.join(ROOT, "node_modules", ".onenote-yargs-"));
try {
  fs.writeFileSync(path.join(dir, "index.ts"), source);
  await import(pathToFileURL(path.join(dir, "index.ts")).href);
} finally {
  fs.rmSync(dir, { recursive: true, force: true });
}

let out: string[] = [];
let err: string[] = [];
let reached: any;
const real = { log: console.log, error: console.error };
(globalThis as any).__reached = (argv: any) => {
  reached = argv;
  return true;
};
function run(args: string[]) {
  out = [];
  err = [];
  reached = undefined;
  code = undefined;
  console.log = (...a: unknown[]) => void out.push(a.join(" "));
  console.error = (...a: unknown[]) => void err.push(a.join(" "));
  try {
    (globalThis as any).__run(args);
  } catch (e) {
    if (!(e instanceof Exit)) throw e;
  } finally {
    Object.assign(console, real);
  }
  return { code, out, err, reached };
}

const LANGUAGE_VARIABLES = ["LC_ALL", "LC_MESSAGES", "LANG", "LANGUAGE"];
for (const name of LANGUAGE_VARIABLES) delete process.env[name];

if (mode === "help") {
  // Every command there is, found from the help itself.
  const commands: string[][] = [[]];
  const helpOf = (words: string[]) => {
    const r = run([...words, "--help"]);
    if (r.code !== 0 || r.err.length || r.out.length !== 1) throw new Error(`${words.join(" ")} --help: ${JSON.stringify(r)}`);
    return r.out[0]!;
  };
  for (let i = 0; i < commands.length; i++) {
    const words = commands[i]!;
    const help = helpOf(words);
    if (!help.includes("\nCommands:\n")) continue;
    for (const line of help.split("\n")) {
      const m = line.match(new RegExp(`^  ${["onenote", ...words].join(" ")} ([a-z-]+)(?= |$)`));
      if (m) commands.push([...words, m[1]!]);
    }
  }
  const locales = path.join(ROOT, "node_modules/yargs/locales");
  const names = fs.readdirSync(locales).filter((name) => name.endsWith(".json")).map((name) => name.slice(0, -5)).sort();
  const said = (args: string[]) => {
    const r = run(args);
    if (r.code !== 1 || r.err.length !== 2) throw new Error(`${args.join(" ")}: ${JSON.stringify(r)}`);
    return r.err[1]!.slice(1);
  };
  const languages: Record<string, unknown> = {};
  for (const name of ["", ...names]) {
    process.env.LC_ALL = name;
    languages[name] = {
      help: Object.fromEntries(commands.map((words) => [words.join(" ") || "onenote", helpOf(words)])),
      // Each sentence with placeholders that are what they stand for.
      says: {
        "not-enough-0": said(["cp"]),
        "not-enough-1": said(["cp", "x"]),
        "missing-1": said(["pages", "append", "x"]),
        "missing-2": said(["sections", "create"]),
        "unknown-1": said(["ls", "x", "UNKNOWN"]),
        "unknown-2": said(["ls", "x", "UNKNOWN", "AGAIN"]),
        choices: said(["export", "x", "y", "--format", "GIVEN"]),
      },
    };
  }
  fs.writeFileSync(file, JSON.stringify(languages));
} else {
  // mulberry32
  let state = Number(seed) >>> 0;
  const random = () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const pick = <T>(list: T[]): T => list[Math.floor(random() * list.length)]!;
  const shuffle = <T>(list: T[]): T[] => {
    for (let i = list.length - 1; i > 0; i--) {
      const j = Math.floor(random() * (i + 1));
      [list[i], list[j]] = [list[j]!, list[i]!];
    }
    return list;
  };
  const COMMANDS = `ls;list;notebooks list;notebooks ls;notebooks get;notebooks create;notebooks rename;sections list;sections get;sections create;sections rename;section-groups list;pages list;pages ls;pages get;pages content;pages create;pages delete;pages rename;pages append;pages update;rm;delete;cp;rename;open;read;export;sync;reindex;search;init;auth login;auth logout;auth list;auth whoami;auth setup;upgrade;notebooks;sections;section-groups;pages;auth;`.split(";").map((c) => c.split(" ").filter(Boolean));
  const OPTIONS = "--json --limit --notebook -n --notebook-id --section -s --section-id --title -t --body -b --md --sha --content -c --target --action -a --position -p --name --html --assets-dir --format --account --online -o --offset --group -g --compact --max-lines -m --since --all --check --to --ref --url --help -h --version -v --bogus -x --foo-bar --constructor --no-json --Json --a.b -ab -n5 -n=q -- - --- -5".split(" ");
  const WORDS = ["Work", "a/b", "x y", "", " ", "5", "1e3", "0x10", "007", "-5", "true", "false", "help", "ls", "list", "get", "create", "pages", "'q'", '"q"', "'", "é 😀", "append", "insert", "replace", "before", "after", "title", "body", "md", "html", "a\nb", "a=b", "undefined", "- item", "constructor", "toString", "__proto__"];
  const VALUED = ["--title=", "--content=", "--name=", "--notebook=", "--section=", "--sha=", "--format=", "--action=", "--target=", "--position=", "--limit=", "--json=", "--bogus=", "--body="];
  // What a command takes, so that many of the lines are whole.
  const WHOLE: Record<string, string[][]> = {
    "sections create": [["--notebook", "-n", "--notebook-id"], ["--name"]],
    "pages create": [["--section", "-s"], ["--title", "-t"], ["--body", "-b", "--md"]],
    "pages append": [["--content", "-c"]],
    "pages update": [["--target", "-t"], ["--action", "-a"], ["--content", "-c"], ["--position", "-p", "--md", "--sha"]],
  };
  const lines: string[] = [];
  for (let n = 0; n < Number(count); n++) {
    const command = random() < 0.03 ? [] : pick(COMMANDS);
    const rest: string[][] = [];
    const words = Math.floor(random() * 3.4);
    for (let i = 0; i < words; i++) rest.push([pick(WORDS)]);
    if (random() < 0.75) {
      for (const names of WHOLE[command.join(" ")] ?? []) {
        if (random() > 0.85) continue;
        const name = pick(names);
        const value = name === "--action" || name === "-a" ? pick(["append", "insert", "replace", "nope"]) : name === "--position" || name === "-p" ? pick(["before", "after", "mid", ""]) : pick(WORDS);
        rest.push(name === "--md" ? [name] : name.startsWith("--") && random() < 0.4 ? [`${name}=${value}`] : [name, value]);
      }
    }
    if (random() < 0.5) {
      const more = Math.floor(random() * 3);
      for (let i = 0; i < more; i++) rest.push(random() < 0.25 ? [pick(VALUED) + pick(WORDS)] : random() < 0.6 ? [pick(OPTIONS), pick(WORDS)] : [pick(OPTIONS)]);
    }
    // Mostly in order after the command; now and then anywhere.
    shuffle(rest);
    const args = random() < 0.92 ? [...command, ...rest.flat()] : shuffle([...rest.flat(), ...command]);
    let r;
    let outcome: unknown;
    try {
      r = run(args);
    } catch (e) {
      outcome = ["throws", String(e)];
    }
    if (r) {
      if (r.reached !== undefined) {
        const values: Record<string, unknown> = {};
        for (const name of Object.keys(r.reached).sort()) if (/^[a-z][a-z-]+$/.test(name) && r.reached[name] !== undefined) values[name] = r.reached[name];
        outcome = ["run", r.reached._.map(String), values];
      } else if (r.code === 0) outcome = r.out[0]!.includes("\n") ? ["help", r.out[0]] : ["version"];
      else outcome = ["fail", r.err[0], r.err.slice(1).join("\n")];
    }
    lines.push(`${JSON.stringify(args)}\t${JSON.stringify(outcome)}`);
  }
  fs.writeFileSync(file, `${lines.join("\n")}\n`);
}
