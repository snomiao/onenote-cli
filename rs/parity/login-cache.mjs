#!/usr/bin/env node
// The token cache a parity case leaves behind, for an `after` line: the text
// of ~/.onenote-cli/msal-cache.json byte for byte, with a line break before
// every entry and field so that a difference can be read, and with the times
// that depend on when the case ran written as the time from now: `<now>` for
// one in the last or next two minutes, `<now+3600>` for a later one, to five
// minutes. Then the file's mode, where the system has one, and what is beside
// it that should not be.
//
//   node rs/parity/login-cache.mjs <home>
//
// The tokens in it are the cases' own (rs/parity/auth.mjs), and <home> must be
// a parity run's.

import fs from "node:fs";
import path from "node:path";

const home = process.argv[2];
if (!home || !/rustify-parity-/.test(home)) {
  console.error(`login-cache.mjs: ${home ?? "no directory"} is not inside a parity run's directory`);
  process.exit(1);
}
const dir = path.join(home, ".onenote-cli");
const file = path.join(dir, "msal-cache.json");
if (!fs.existsSync(file)) {
  console.log("no token cache");
} else {
  const now = Date.now() / 1000;
  const text = fs.readFileSync(file, "utf8");
  const shown = text
    .replace(/"(cached_at|expires_on|extended_expires_on|refresh_on)":"(\d{10})(\.\d+)?"/g, (all, name, time, rest = "") => {
      const from = Number(time) - now;
      if (Math.abs(from) > 90 * 86400) return all;
      const near = Math.abs(from) < 150 ? "" : `${from > 0 ? "+" : "-"}${Math.round(Math.abs(from) / 300) * 300}`;
      return `"${name}":"<now${near}>${rest}"`;
    })
    .replace(/([{,])"/g, '$1\n"');
  console.log(shown);
  if (process.platform !== "win32") console.log(`mode ${(fs.statSync(file).mode & 0o7777).toString(8)}${fs.lstatSync(file).isSymbolicLink() ? ", a link" : ""}`);
}
if (fs.existsSync(dir)) for (const name of fs.readdirSync(dir)) if (/^msal-cache\.json./.test(name)) console.log(`left behind: ${name}`);
