// What is in a search index, for rs/parity/sync.mjs: its tables, its pages in
// the order of their names, every word the full-text table knows with the
// numbers of pages and places it is in, and whether SQLite finds the file in
// order. The index is copied first, so that looking changes nothing.
//
//   bun rs/parity/index-rows.ts <search.db>
import { Database } from "bun:sqlite";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

const [file] = process.argv.slice(2);
if (!file || !fs.statSync(file, { throwIfNoEntry: false })?.isFile()) {
  console.log("no index");
  process.exit(0);
}
const dir = fs.mkdtempSync(path.join(os.tmpdir(), "rustify-parity-rows-"));
try {
  const copy = path.join(dir, "search.db");
  for (const end of ["", "-wal"]) if (fs.existsSync(file + end)) fs.copyFileSync(file + end, copy + end);
  const db = new Database(copy);
  const out: unknown[] = [];
  out.push(db.query("PRAGMA integrity_check").all());
  out.push(db.query("SELECT type, name, sql FROM sqlite_master WHERE name NOT LIKE 'pages_fts_%' ORDER BY name").all());
  out.push(...db.query("SELECT section, notebook, title, body, web_url, page_guid, has_todo, has_done, tags, tag_lines, account, last_modified, typeof(has_todo) t FROM pages ORDER BY notebook, section, account, page_guid, title, body").all());
  db.run("CREATE VIRTUAL TABLE temp.words USING fts5vocab('main', 'pages_fts', 'col')");
  // One line for all of them: a search of the words of each page, too.
  out.push(db.query("SELECT term, col, doc, cnt FROM temp.words ORDER BY term, col").all().map((r: any) => `${r.term}:${r.col}:${r.doc}:${r.cnt}`).join(" "));
  out.push(db.query("SELECT COUNT(*) n FROM pages_fts f JOIN pages p ON p.id = f.rowid WHERE pages_fts MATCH 'plan'").all());
  db.close();
  for (const line of out) console.log(JSON.stringify(line));
} finally {
  fs.rmSync(dir, { recursive: true, force: true });
}
