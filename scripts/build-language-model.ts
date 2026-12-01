/**
 * Trains the Georgian and English letter models that pasted-text detection
 * uses, and measures how well detection does.
 *
 * Georgian: the Georgian words in a folder of documents (legacy-font text
 * converted with its table, plus text already in Unicode), and optionally in
 * a folder of EPUBs for a broader vocabulary (--books). English: the
 * system word list plus the Latin words set in ordinary fonts in the same
 * documents. Only letter counts are written out, not the documents' text.
 *
 *     npx tsx scripts/build-language-model.ts samples/ [--books dir]   write src/core/language-model.json
 *     npx tsx scripts/build-language-model.ts samples/ --eval     train on .doc, test on .docx and back
 *     npx tsx scripts/build-language-model.ts samples/ --tune     pick detect() parameters on one split
 */

import { existsSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_PARAMS, detect, type Models, type Params } from "../src/core/detect.ts";
import { CharModel, countWords, type Counts } from "../src/core/lm.ts";
import { TABLES, convert, tableFor } from "../src/core/tables.ts";
import type { ReadDocument } from "../src/model.ts";
import { readDocument } from "../src/read.ts";
import { strFromU8, unzipSync } from "fflate";

const WORD_LIST = "/usr/share/dict/words";
const OUT = "src/core/language-model.json";

interface Doc {
  name: string;
  doc: ReadDocument;
}

function load(folder: string): Doc[] {
  return readdirSync(folder)
    .filter((n) => /\.docx?$/i.test(n) && !n.startsWith("~$"))
    .sort()
    .map((name) => ({ name, doc: readDocument(new Uint8Array(readFileSync(join(folder, name)))) }));
}

function* georgianWords(docs: Doc[]): Generator<string> {
  for (const { doc } of docs) {
    for (const s of doc.segments) {
      const t = tableFor(s.font);
      yield* (t ? convert(s.text, t) : s.text).match(/[ა-ჿ]+/gu) ?? [];
    }
  }
}

/** Georgian words in the XHTML of each EPUB in a folder. */
function* bookWords(folder: string | undefined): Generator<string> {
  if (!folder) return;
  for (const name of readdirSync(folder).filter((n) => n.endsWith(".epub")).sort()) {
    const files = unzipSync(new Uint8Array(readFileSync(join(folder, name))));
    for (const [path, bytes] of Object.entries(files)) {
      if (!/\.x?html?$/i.test(path)) continue;
      const text = strFromU8(bytes).replace(/<[^>]*>/g, " ");
      yield* text.match(/[\u10D0-\u10FF]+/gu) ?? [];
    }
  }
}

function* englishWords(docs: Doc[]): Generator<string> {
  if (existsSync(WORD_LIST)) {
    for (const w of readFileSync(WORD_LIST, "utf8").split("\n")) if (/^[a-z]+$/i.test(w)) yield w.toLowerCase();
  }
  for (const { doc } of docs) {
    for (const s of doc.segments) {
      if (tableFor(s.font)) continue;
      for (const w of s.text.match(/[a-z]+/giu) ?? []) yield w.toLowerCase();
    }
  }
}

/** Adds b to a, scaled so both sources weigh the same in total. */
function mix(a: Counts, b: Counts): Counts {
  const total = (c: Counts) => Object.values(c.uni).reduce((x, y) => x + y, 0);
  const k = total(a) / (total(b) || 1);
  const add = (x: Record<string, number>, y: Record<string, number>) => {
    const out = { ...x };
    for (const [key, n] of Object.entries(y)) out[key] = (out[key] ?? 0) + n * k;
    return Object.fromEntries(Object.entries(out).map(([key, n]) => [key, Math.round(n * 10) / 10]));
  };
  return { tri: add(a.tri, b.tri), bi: add(a.bi, b.bi), uni: add(a.uni, b.uni) };
}

function train(docs: Doc[], books?: string): { ka: Counts; en: Counts } {
  const ka = countWords(georgianWords(docs));
  return { ka: books ? mix(ka, countWords(bookWords(books))) : ka, en: countWords(englishWords(docs)) };
}

interface Score {
  legacyWords: number;
  legacyRight: number;
  otherWords: number;
  otherWronglyConverted: number;
  examples: { missed: string[]; wrong: string[] };
}

/** Pastes each paragraph's plain text into detect() and compares with what the fonts say. */
function evaluate(docs: Doc[], models: Models, params: Params = DEFAULT_PARAMS): Score {
  const score: Score = { legacyWords: 0, legacyRight: 0, otherWords: 0, otherWronglyConverted: 0, examples: { missed: [], wrong: [] } };
  for (const { doc } of docs) {
    const paragraphs = new Map<number, { text: string; expected: string[] }>();
    for (const s of doc.segments) {
      const p = paragraphs.get(s.paragraph) ?? { text: "", expected: [] };
      const t = tableFor(s.font);
      for (const c of s.text) {
        p.text += c;
        p.expected.push(t ? convert(c, t) : c);
      }
      paragraphs.set(s.paragraph, p);
    }
    for (const { text, expected } of paragraphs.values()) {
      let pos = 0;
      for (const piece of detect(text, models, params)) {
        const chars = [...piece.original];
        const want = expected.slice(pos, pos + chars.length).join("");
        pos += chars.length;
        if (!/\p{L}/u.test(piece.original)) continue;
        if (want !== piece.original) {
          score.legacyWords++;
          if (piece.text === want) score.legacyRight++;
          else if (score.examples.missed.length < 25) score.examples.missed.push(`${piece.original} → ${piece.text} (want ${want})`);
        } else {
          score.otherWords++;
          if (piece.text !== piece.original) {
            score.otherWronglyConverted++;
            if (score.examples.wrong.length < 25) score.examples.wrong.push(`${piece.original} → ${piece.text}`);
          }
        }
      }
    }
  }
  return score;
}

function report(label: string, s: Score): void {
  const pct = (a: number, b: number) => ((100 * a) / (b || 1)).toFixed(2);
  console.log(`\n${label}`);
  console.log(`  legacy-font words converted correctly: ${s.legacyRight}/${s.legacyWords} (${pct(s.legacyRight, s.legacyWords)}%)`);
  console.log(`  other words wrongly converted:        ${s.otherWronglyConverted}/${s.otherWords} (${pct(s.otherWronglyConverted, s.otherWords)}%)`);
  console.log(`  missed or wrong, e.g.:\n    ${s.examples.missed.join("\n    ")}`);
  console.log(`  converted by mistake, e.g.:\n    ${s.examples.wrong.join("\n    ")}`);
}

function main(): void {
  const args = process.argv.slice(2);
  const booksIdx = args.indexOf("--books");
  const books = booksIdx >= 0 ? args[booksIdx + 1] : undefined;
  const folder = args.find((a, i) => !a.startsWith("--") && i !== booksIdx + 1);
  if (!folder) {
    console.error("usage: npx tsx scripts/build-language-model.ts <folder> [--eval]");
    process.exit(2);
  }
  const docs = load(folder);
  const models = (c: { ka: Counts; en: Counts }): Models => ({ ka: new CharModel(c.ka), en: new CharModel(c.en) });

  if (args.includes("--tune")) {
    const doc = docs.filter((d) => d.doc.format === "doc");
    const docx = docs.filter((d) => d.doc.format === "docx");
    const mA = models(train(doc, books));
    const mB = models(train(docx, books));
    // A wrongly converted Latin word costs twice a missed Georgian one: it damages text that was fine.
    const cost = (s: Score) => s.legacyWords - s.legacyRight + 2 * s.otherWronglyConverted;
    let best: { p: Params; c: number } | undefined;
    for (const dropped of [0.5, 1, 1.5])
      for (const notGeorgian of [0.5, 1, 2])
        for (const sw of [1, 2, 3, 4])
          for (const atBreak of [0.25, 0.5, 1])
            for (const bias of [-0.2, 0, 0.2, 0.4]) {
              const p = { dropped, notGeorgian, switch: sw, switchAtBreak: sw * atBreak, bias };
              const c = cost(evaluate(docx, mA, p));
              if (!best || c < best.c) best = { p, c };
            }
    console.log("best on .doc→.docx:", JSON.stringify(best!.p));
    report("trained on .doc, tested on .docx (tuned here)", evaluate(docx, mA, best!.p));
    report("trained on .docx, tested on .doc (held out)", evaluate(doc, mB, best!.p));
    return;
  }
  if (args.includes("--eval")) {
    const doc = docs.filter((d) => d.doc.format === "doc");
    const docx = docs.filter((d) => d.doc.format === "docx");
    report("trained on .doc, tested on .docx", evaluate(docx, models(train(doc, books))));
    report("trained on .docx, tested on .doc", evaluate(doc, models(train(docx, books))));
    return;
  }
  const counts = train(docs, books);
  writeFileSync(OUT, JSON.stringify(counts));
  const size = (c: Counts) => Object.keys(c.tri).length;
  console.log(`wrote ${OUT}: Georgian ${size(counts.ka)} trigrams, English ${size(counts.en)}; tables ${Object.keys(TABLES).join(", ")}`);
}

main();
