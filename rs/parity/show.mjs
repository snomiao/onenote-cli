#!/usr/bin/env node
// What a command wrote, for an `after` line: every regular file below the
// directories named, in the order of their paths, with its text, or for one
// that is not text its size and SHA-1.
//
//   node rs/parity/show.mjs <directory>...

import { createHash } from "node:crypto";
import fs from "node:fs";

const found = [];
function walk(dir) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const path = `${dir}/${entry.name}`;
    if (entry.isDirectory()) {
      found.push([`${path}/`]);
      walk(path);
    } else if (entry.isFile()) found.push([path, fs.readFileSync(path)]);
  }
}
for (const dir of process.argv.slice(2)) if (fs.existsSync(dir)) walk(dir);
found.sort(([a], [b]) => (a < b ? -1 : 1));
for (const [path, bytes] of found) {
  if (!bytes) console.log(path);
  else if (Buffer.from(bytes.toString("utf8"), "utf8").equals(bytes)) console.log(`== ${path}\n${bytes.toString("utf8")}\n==`);
  else console.log(`== ${path} ${bytes.length} bytes, sha1 ${createHash("sha1").update(bytes).digest("hex")}`);
}
