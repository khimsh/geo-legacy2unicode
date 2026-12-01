/**
 * Draws the 1200×630 preview image that link previews (Facebook, Messenger,
 * Slack…) show for the page. Text is drawn as outlines from the page's own
 * Noto fonts, so the image looks the same wherever it is rendered.
 *
 *     npx tsx scripts/social-image.ts public/social.svg
 *     sips -s format png public/social.svg --out public/social.png
 */

import { readFileSync, writeFileSync } from "node:fs";
import opentype, { type Font } from "opentype.js";

const FILES = "node_modules/@fontsource";
const load = (path: string): Font => {
  const b = readFileSync(`${FILES}/${path}`);
  return opentype.parse(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength));
};
// Fontsource splits each font into a Georgian and a Latin file; pick per character.
const serif = [load("noto-serif-georgian/files/noto-serif-georgian-georgian-600-normal.woff"), load("noto-serif-georgian/files/noto-serif-georgian-latin-600-normal.woff")];
const sans = [load("noto-sans-georgian/files/noto-sans-georgian-georgian-400-normal.woff"), load("noto-sans-georgian/files/noto-sans-georgian-latin-400-normal.woff")];

/** SVG path data from opentype.js commands (its own formatter can emit NaN). */
function pathData(cmds: { type: string; x?: number; y?: number; x1?: number; y1?: number; x2?: number; y2?: number }[]): string {
  const n = (v: number | undefined) => (Number.isFinite(v) ? Math.round(v! * 10) / 10 : 0);
  return cmds
    .map((c) => {
      if (c.type === "Z") return "Z";
      if (c.type === "C") return `C${n(c.x1)} ${n(c.y1)} ${n(c.x2)} ${n(c.y2)} ${n(c.x)} ${n(c.y)}`;
      if (c.type === "Q") return `Q${n(c.x1)} ${n(c.y1)} ${n(c.x)} ${n(c.y)}`;
      return `${c.type}${n(c.x)} ${n(c.y)}`;
    })
    .join("");
}

/** Path data for a line of text, and its width. */
function line(fonts: Font[], text: string, x: number, y: number, size: number): { d: string; width: number } {
  let d = "";
  let cx = x;
  for (const ch of text) {
    const font = fonts.find((f) => f.hasChar(ch)) ?? fonts[0]!;
    const glyph = font.charToGlyph(ch);
    const cmds = glyph.getPath(cx, y, size).commands;
    if (cmds.some((c) => Object.values(c).some((v) => typeof v === "number" && !Number.isFinite(v)))) {
      throw new Error(`non-finite coordinate in glyph for ${JSON.stringify(ch)}`);
    }
    d += pathData(cmds);
    cx += ((glyph.advanceWidth ?? font.unitsPerEm / 2) / font.unitsPerEm) * size;
  }
  return { d, width: cx - x };
}

const W = 1200;
const H = 630;
const encoded = line(sans, "Zveli Sriftidan unikodSi", 90, 200, 44);
const title1 = line(serif, "ძველი შრიფტიდან", 90, 310, 92);
const title2 = line(serif, "უნიკოდში", 90, 420, 92);
const sub1 = line(sans, "AcadNusx, LitNusx და სხვა ძველი ქართული შრიფტები", 90, 515, 32);
const sub2 = line(sans, "ტექსტი და Word-ის ფაილი. ფაილი არსად იგზავნება.", 90, 563, 32);

const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
<rect width="${W}" height="${H}" fill="#f5f6f8"/>
<rect x="0" y="0" width="${W}" height="14" fill="#5b3fa0"/>
<path d="${encoded.d}" fill="#5d6273"/>
<rect x="90" y="184" width="${encoded.width.toFixed(1)}" height="3.5" fill="#5b3fa0"/>
<path d="${title1.d}" fill="#1d2233"/>
<path d="${title2.d}" fill="#1d2233"/>
<path d="${sub1.d}" fill="#5d6273"/>
<path d="${sub2.d}" fill="#5d6273"/>
</svg>`;

const out = process.argv[2] ?? "public/social.svg";
writeFileSync(out, svg);
console.log(`wrote ${out}`);
