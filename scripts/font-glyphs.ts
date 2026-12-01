/**
 * Shows what a legacy font draws for each key, so a table can be checked
 * against the font itself rather than against guesses from documents.
 *
 * Prints, for each printable ASCII character, the Windows-1252 punctuation
 * Word inserts, and the Latin-1 range (where some fonts put Georgian): the glyph's name, how many contours it has (0 is
 * an empty glyph: the font draws nothing), its width, and which other
 * characters share the same outline. With --svg, also writes a sheet of
 * every glyph for looking at.
 *
 *     npx tsx scripts/font-glyphs.ts fonts/acadnusx.ttf [--svg sheet.svg] [--range C0-E5]
 */

import { readFileSync, writeFileSync } from "node:fs";
import opentype, { type Glyph } from "opentype.js";

const ASCII = Array.from({ length: 0x7f - 0x21 }, (_, i) => String.fromCharCode(0x21 + i));
const LATIN1 = Array.from({ length: 0x100 - 0xa1 }, (_, i) => String.fromCharCode(0xa1 + i)); // Kolkheti-style fonts
const WORD_PUNCTUATION = [..."‘’“”„–—…•№"];

function contours(g: Glyph): number {
  return g.path.commands.filter((c) => c.type === "M").length;
}

function main(): void {
  const args = process.argv.slice(2);
  const file = args.find((a) => /\.(ttf|otf)$/i.test(a));
  const svgIdx = args.indexOf("--svg");
  const svgOut = svgIdx >= 0 ? args[svgIdx + 1] : undefined;
  if (!file) {
    console.error("usage: npx tsx scripts/font-glyphs.ts <font.ttf> [--svg sheet.svg]");
    process.exit(2);
  }
  const bytes = readFileSync(file);
  const font = opentype.parse(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));

  const rangeIdx = args.indexOf("--range");
  const range = rangeIdx >= 0 ? args[rangeIdx + 1]!.split("-").map((h) => parseInt(h, 16)) : undefined;
  const wanted = range
    ? Array.from({ length: range[1]! - range[0]! + 1 }, (_, i) => String.fromCodePoint(range[0]! + i))
    : [...ASCII, ...WORD_PUNCTUATION, ...LATIN1];
  const chars = wanted.filter((c) => font.hasChar(c));
  const missing = wanted.filter((c) => !font.hasChar(c));

  // Characters that share an outline (same path data) draw the same shape.
  const byOutline = new Map<string, string[]>();
  for (const c of chars) {
    const d = font.charToGlyph(c).path.toPathData(0);
    if (d) byOutline.set(d, [...(byOutline.get(d) ?? []), c]);
  }

  console.log("char  code    glyph name        contours  width  same outline as");
  for (const c of chars) {
    const g = font.charToGlyph(c);
    const d = g.path.toPathData(0);
    const twins = (byOutline.get(d) ?? []).filter((x) => x !== c).join(" ");
    const code = "U+" + c.codePointAt(0)!.toString(16).toUpperCase().padStart(4, "0");
    console.log(
      `${c.padEnd(5)} ${code}  ${(g.name ?? "-").padEnd(17)} ${String(contours(g)).padStart(8)}  ${String(g.advanceWidth ?? "-").padStart(5)}  ${twins}`,
    );
  }
  if (missing.length) console.log(`\nnot in the font: ${missing.join(" ")}`);

  if (svgOut) {
    const cell = 90;
    const perRow = Math.ceil(Math.sqrt(chars.length));
    const size = 56;
    const rows = Math.ceil(chars.length / perRow);
    let body = "";
    chars.forEach((c, i) => {
      const x = (i % perRow) * cell;
      const y = Math.floor(i / perRow) * cell;
      const path = font.charToGlyph(c).getPath(x + 20, y + 70, size).toPathData(1);
      body += `<rect x="${x}" y="${y}" width="${cell}" height="${cell}" fill="none" stroke="#ccc"/>`;
      body += `<text x="${x + 4}" y="${y + 14}" font-family="Menlo" font-size="12" fill="#c00">${c.replace("&", "&amp;").replace("<", "&lt;")}</text>`;
      body += `<path d="${path}" fill="#000"/>`;
    });
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${perRow * cell}" height="${rows * cell}"><rect width="100%" height="100%" fill="#fff"/>${body}</svg>`;
    writeFileSync(svgOut, svg);
    console.log(`\nwrote ${svgOut}`);
  }
}

main();
