#!/usr/bin/env node
// The notebook list that path resolution keeps in the package directory
// (<package>/.onenote/notebooks.json, src/graph.ts getCachedNotebooks), for
// the Graph parity cases (rs/parity-graph.gen.mjs).
//
//   node rs/parity/notebooks-cache.mjs show <file>
//       prints the file, with its `cachedAt` replaced by "<just now>" when
//       it is a time as toISOString() writes it, from the last five
//       minutes, and by "<N minutes ago>" for an older one (to the nearest
//       minute: what the setup line of a case wrote); anything else in it
//       is printed as it is. "(no file)" when there is none.
//   node rs/parity/notebooks-cache.mjs write <file> <minutes old> <list.json>
//       writes one, as the TypeScript does, with the notebooks of
//       <list.json> and a `cachedAt` that many minutes back.

import fs from "node:fs";
import path from "node:path";

const [mode, file, ...rest] = process.argv.slice(2);
if (mode === "show" && file) {
  if (!fs.existsSync(file)) {
    console.log("(no file)");
    process.exit(0);
  }
  const text = fs.readFileSync(file, "utf8");
  const match = text.match(/"cachedAt": "(\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z)"/);
  const age = match ? Date.now() - Date.parse(match[1]) : NaN;
  const shown = !(age >= 0) ? null : age < 5 * 60 * 1000 ? "<just now>" : `<${Math.round(age / 60000)} minutes ago>`;
  process.stdout.write(shown ? text.replace(match[1], shown) : text);
  process.stdout.write("\n");
} else if (mode === "write" && file && rest.length === 2) {
  const [minutes, list] = rest;
  const notebooks = JSON.parse(fs.readFileSync(list, "utf8"));
  fs.mkdirSync(path.dirname(file), { recursive: true });
  const cachedAt = new Date(Date.now() - Number(minutes) * 60 * 1000).toISOString();
  fs.writeFileSync(file, JSON.stringify({ cachedAt, notebooks }, null, 2));
} else {
  console.error("usage: notebooks-cache.mjs show <file> | write <file> <minutes old> <list.json>");
  process.exit(2);
}
