#!/usr/bin/env bun
// What bun says about made-up text that is not quite JSON, for the test in
// rs/src/json.rs, which compares the binary's own words.
//
//   bun rs/parity/json-errors.ts <file> <how many> [<seed>]
//
// writes one line of JSON for each text JSON.parse refuses: [<text>, <message>].
import fs from "node:fs";

const [file, count = "20000", seed = "1"] = process.argv.slice(2);
if (!file) throw new Error("usage: json-errors.ts <file> [<how many> [<seed>]]");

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

const PIECES = ["{", "}", "[", "]", ",", ":", '"', '"a"', '"id":', '"\\u00', '"\\ud83d', '"\\x', '"\\é"', "\\", "'", "'a'", "0", "1", "-", ".", "e", "+", "1.5e3", "true", "false", "null", "tru", "$a", "_", "nope", "é", "😀", "\u00a0", "\ufeff", " ", "\n", "\t", "\u0000", "\u0001", "<", "/", ";", "(", ")", "=", "#", "`", "\u2028", "\x7f"];
const SOUND = ['{"id":"1-a","displayName":"b \\" c","n":[1,-2.5e-3,true,null],"o":{"p":{}}}', '[[],{"a":[{"b":"\\u00e9"}]},"x"]', ' {"error": {"code":"x"}} '];

const lines: string[] = [];
for (let n = 0; n < Number(count); n++) {
  let text: string;
  if (n % 2) {
    text = Array.from({ length: 1 + Math.floor(random() * 6) }, () => pick(PIECES)).join("");
  } else {
    // A sound text, cut off, or with a piece put in the place of some of it.
    const sound = pick(SOUND);
    const at = Math.floor(random() * sound.length);
    text = sound.slice(0, at) + (random() < 0.3 ? "" : pick(PIECES) + sound.slice(at + Math.floor(random() * 4)));
  }
  try {
    JSON.parse(text);
  } catch (error) {
    lines.push(JSON.stringify([text, (error as Error).message.toWellFormed()]));
  }
}
fs.writeFileSync(file, `${lines.join("\n")}\n`);
