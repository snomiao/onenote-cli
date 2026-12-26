#!/usr/bin/env bun
// What the TypeScript makes of made-up pages and Markdown, for the test in
// rs/src/render.rs, which compares the binary's own.
//
//   bun rs/parity/render.ts <file> <how many> [<seed>]
//
// writes one line of JSON for each: ["read", <html>, <Markdown>],
// ["export", <html>, <html>] or ["md", <Markdown>, <html>]. The pages are put
// together from pieces that OneNote writes and from ones that break them:
// tags that do not end, tables in tables, quotes and entities in the wrong
// place. Nothing in them is a media file of Graph's, and links are resolved
// without a search index or a notebook list, so nothing is asked of anybody.
import fs from "node:fs";
import { markdownToHtml } from "../../src/markdown";
import { renderHtmlForExport, renderHtmlForRead } from "../../src/read-render";

const [file, count = "20000", seed = "1"] = process.argv.slice(2);
if (!file) throw new Error("usage: render.ts <file> [<how many> [<seed>]]");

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
const some = (list: string[], most: number) => Array.from({ length: Math.floor(random() * most) }, () => pick(list)).join("");

const GUID = "00000201-0000-4000-8000-0000000004ab";
const TEXT = ["one", " ", "\n", "\t", "\r\n", "&amp;", "&nbsp;", "&lt;b&gt;", "&amp;lt;", "&#39;", "&quot;", "a|b", "[x]", "\\", "$&", "$1", "~~", "é", "😀", "\u00a0", "\ufeff", "\u2028", "\u3000", "<", ">", "\"", "'", "`", "- ", "\ue000TABLE0\ue000", "\ue0010\ue001", "\ue0017\ue001", "ſ", "K", "İ", "\n\n\n"];
const TAGS = ["<p>", "</p>", "<P class='x>y'>", "<br>", "<br />", "<BR/>", "<div style=\"left:1px\">", "</div>", "<ul>", "</ul>", "<li>", "</li>", "<li value=\"2\">", "<h1>", "</h1>", "<h6>", "</H6>", "<b>", "</b>", "<s>", "</s>", "<strike>", "</strike>", "<del>", "</del>", "<sub>", "<span style=\"text-decoration:line-through\">", "<span style='color:red;text-decoration: underline line-through'>", "<span>", "</span>", "<style>p{}</style>", "<style>", "<script>x</script>", "<head><title>T</title></head>", "<head>", "</head>", "<html>", "</html>", "<!-- c -->"];
const TABLES = ["<table>", "<table border=\"1\">", "<TABLE>", "</table>", "</TABLE>", "</table >", "<tr>", "</tr>", "<td>", "</td>", "<td colspan=2>", "<th>", "</th>", "<TR>", "</TR>", "<TD>", "</TD>", "<thead>"];
const URLS = ["https://h.example/a", "https://h.example/a b(c)", "https://h.example/?x=1&amp;y=2", "https://h.example/$&$1$$$'$`", "", " ", "x.png", "mailto:a@b", "/rel", `onenote:Sec.one#Page%20one&amp;section-id={${GUID}}&amp;page-id={${GUID.toUpperCase()}}&amp;end&amp;base-path=https://h.example/x/Work`, `onenote:Se%27c(1)~!.one#&amp;section-id=${GUID}&amp;base-path=https://h.example/x/Work/`, "onenote:#x", "ONENOTE:Sec.one#a&amp;base-path=http://h.example/Work?x=1", `onenote:Sec.one#%C3%BC&amp;section-id=&amp;page-id=x&amp;base-path=https://h.example/Work`];
const attribute = (name: string, value: string) => pick([` ${name}="${value}"`, ` ${name}='${value}'`, ` ${name.toUpperCase()}="${value}"`, ` ${name}=${value}`]);
const element = (): string => {
  const words = () => some(TEXT, 4);
  switch (Math.floor(random() * 4)) {
    case 0:
      return `<a${attribute("href", pick(URLS))}${random() < 0.2 ? " title='x'" : ""}>${words()}${random() < 0.3 ? pick(TAGS) : ""}${words()}${random() < 0.9 ? "</a>" : ""}`;
    case 1:
      return `<img${random() < 0.7 ? attribute("alt", words().replace(/[<>]/g, "")) : ""}${random() < 0.9 ? attribute("src", pick(URLS)) : ""}${random() < 0.4 ? attribute("data-fullres-src", pick(URLS)) : ""}${pick([">", " />", ""])}`;
    case 2:
      return `<object${random() < 0.7 ? attribute("data-attachment", words().replace(/[<>]/g, "")) : ""}${attribute("data", pick(URLS))} type="x/y">${random() < 0.5 ? "</object>" : ""}`;
    default:
      return `<table><tr><td>${words()}</td><td>${random() < 0.4 ? element() : words()}</td></tr>${random() < 0.5 ? `<tr><td>${words()}</td></tr>` : ""}</table>`;
  }
};
const page = () => Array.from({ length: 1 + Math.floor(random() * 14) }, () => (random() < 0.35 ? pick(TEXT) : random() < 0.45 ? pick(TAGS) : random() < 0.5 ? pick(TABLES) : element())).join("");

const MARKS = ["#", "# ", "## ", "####### ", "- ", "* ", "+ ", "1. ", "12. ", "1) ", "> ", ">", "```", "```js", "``` x", "---", "* * *", "_ _ _", "**", "__", "*", "_", "`", "``", "[", "](", "](https://h.example/a)", "](http://ü)", "](x)", ")", "a", "word", "two words", " ", "  ", "\t", "\n", "\n", "\n", "\n\n", "\r\n", "<b>", "&", "\"", "'", "é", "😀", "\u00a0", "\u2028", "$1", "$&", "0", "\\", "\ufeff"];

const lines: string[] = [];
for (let n = 0; n < Number(count); n++) {
  const kind = n % 3;
  if (kind === 0) {
    const markdown = some(MARKS, 24);
    lines.push(JSON.stringify(["md", markdown, markdownToHtml(markdown)]));
  } else {
    const html = page();
    lines.push(JSON.stringify(kind === 1 ? ["read", html, await renderHtmlForRead(html, { downloadAssets: false })] : ["export", html, await renderHtmlForExport(html)]));
  }
}
fs.writeFileSync(file, `${lines.join("\n")}\n`);
