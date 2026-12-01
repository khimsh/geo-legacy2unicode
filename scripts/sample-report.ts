/**
 * Reports the fonts in a folder of Word documents, and tests the legacy
 * tables on them.
 *
 * For each .docx and .doc: its format, the fonts its text is set in and how
 * many characters each holds, and a few example passages per font, shown
 * before and after conversion for legacy fonts. At the end, every character
 * that legacy-font runs contain but the table doesn't map, with contexts.
 *
 *     npm run report -- samples/ [--examples 3]
 */

import { readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { convert, isGeorgian, tableFor } from "../src/core/tables.ts";
import type { Segment } from "../src/model.ts";
import { readDocument } from "../src/read.ts";

const IGNORED = new Set([..."0123456789.,;:!?()-–—\"'«»%/[]*+=<>…•§№"]);

function short(s: string, n = 90): string {
  s = s.replace(/\s+/g, " ").trim();
  return [...s].length <= n ? s : [...s].slice(0, n - 1).join("") + "…";
}

const nonSpace = (s: string) => s.replace(/\s/g, "").length;
const letters = (s: string) => [...s].filter((c) => /\p{L}/u.test(c)).length;

/** k passages spread through the document, preferring ones with many letters. */
function examples(segs: Segment[], k: number): Segment[] {
  segs = segs.filter((s) => s.text.trim());
  const good = segs.filter((s) => letters(s.text) >= 15);
  const pool = good.length ? good : segs;
  if (pool.length <= k) return pool;
  if (k <= 1) return pool.slice(0, 1);
  return Array.from({ length: k }, (_, i) => pool[Math.round((i * (pool.length - 1)) / (k - 1))]!);
}

function main(): void {
  const args = process.argv.slice(2);
  const folder = args.find((a) => !a.startsWith("--"));
  const exIdx = args.indexOf("--examples");
  const k = exIdx >= 0 ? Number(args[exIdx + 1]) : 3;
  if (!folder) {
    console.error("usage: npm run report -- <folder> [--examples N]");
    process.exit(2);
  }

  const unmapped = new Map<string, { count: number; contexts: string[] }>();
  const seen = new Map<string, number>();

  const names = readdirSync(folder)
    .filter((n) => /\.docx?$/i.test(n) && !n.startsWith("~$"))
    .sort();
  for (const name of names) {
    let doc;
    try {
      doc = readDocument(new Uint8Array(readFileSync(join(folder, name))));
    } catch (e) {
      console.log(`\n## ${name}\n  could not read: ${e instanceof Error ? e.message : e}`);
      continue;
    }
    console.log(`\n## ${name}\n  format: ${doc.format}`);
    for (const n of doc.notes) console.log(`  note: ${n}`);

    const stories = new Map<string, number>();
    const byFont = new Map<string, Segment[]>();
    for (const s of doc.segments) {
      const list = byFont.get(s.font) ?? [];
      list.push(s);
      byFont.set(s.font, list);
      stories.set(s.story, (stories.get(s.story) ?? 0) + s.text.length);
    }
    const storyList = [...stories].sort((a, b) => b[1] - a[1]).map(([s, n]) => `${s} ${n}`);
    console.log(`  text by part: ${storyList.join(", ")}`);

    const total = doc.segments.reduce((n, s) => n + nonSpace(s.text), 0) || 1;
    const ranked = [...byFont]
      .map(([font, segs]) => ({ font, segs, n: segs.reduce((n, s) => n + nonSpace(s.text), 0) }))
      .filter((f) => f.n > 0)
      .sort((a, b) => b.n - a.n);
    console.log("  fonts (non-space characters, share, of which Georgian Unicode):");
    for (const { font, segs, n } of ranked) {
      const geo = segs.reduce((g, s) => g + [...s.text].filter(isGeorgian).length, 0);
      const share = ((100 * n) / total).toFixed(1).padStart(5);
      const mark = tableFor(font) ? "  [legacy]" : "";
      console.log(`    ${(font || "?").padEnd(28)} ${String(n).padStart(7)}  ${share}%  geo ${String(geo).padStart(6)}${mark}`);
    }

    for (const { font, segs } of ranked) {
      const table = tableFor(font);
      console.log(`  -- ${font}`);
      for (const s of examples(segs, k)) {
        console.log(`     [${s.story}] ${short(s.text)}`);
        if (table) console.log(`          →  ${short(convert(s.text, table))}`);
      }
      if (!table) continue;
      for (const s of segs) {
        const chars = [...s.text];
        chars.forEach((c, i) => {
          if (/\s/.test(c)) return;
          seen.set(c, (seen.get(c) ?? 0) + 1);
          if (table.has(c) || IGNORED.has(c)) return;
          const u = unmapped.get(c) ?? { count: 0, contexts: [] };
          u.count++;
          if (u.contexts.length < 6) {
            const ctx = chars.slice(Math.max(0, i - 12), i).join("") + "⟦" + c + "⟧" + chars.slice(i + 1, i + 13).join("");
            u.contexts.push(`${[...name].slice(0, 20).join("").padEnd(20)} ${short(ctx, 40)}  →  ${short(convert(ctx, table), 40)}`);
          }
          unmapped.set(c, u);
        });
      }
    }
  }

  console.log("\n\n# Characters in legacy-font runs that the table leaves as they are");
  console.log("  (digits and common punctuation omitted; ⟦⟧ marks the character)");
  for (const [c, u] of [...unmapped].sort((a, b) => b[1].count - a[1].count)) {
    const cp = c.codePointAt(0)!.toString(16).toUpperCase().padStart(4, "0");
    console.log(`\n  ${JSON.stringify(c)} U+${cp}  ×${u.count}`);
    for (const ctx of u.contexts) console.log(`      ${ctx}`);
  }
  console.log("\n# All characters seen in legacy-font runs, by frequency");
  console.log("  " + [...seen].sort((a, b) => b[1] - a[1]).map(([c, n]) => `${c}:${n}`).join(" "));
}

main();
