/**
 * Converts a .docx: the text of every run set in a legacy font becomes
 * Unicode, and the run is set to a Unicode font. Everything else in the
 * package is left byte for byte.
 *
 * Covered: the main document, headers, footers, footnotes, endnotes and
 * comments, including text boxes and tracked deletions. Every other mention
 * of a legacy font is renamed too (paragraph marks, styles, document
 * defaults, the font table), so Word doesn't ask for a font no text uses.
 * The one exception is list labels made of letters, which only a legacy font
 * draws as Georgian (see numbering.ts).
 */

import type { Document, Element } from "@xmldom/xmldom";
import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from "fflate";
import { convert, tableFor } from "../core/tables.ts";
import { convertNumbering, type LabelUse } from "./numbering.ts";
import { fontResolver, storyParts } from "./read.ts";
import { W, child, children, isW, parseXml, serializeXml } from "./xml.ts";

export const DEFAULT_UNICODE_FONT = "Sylfaen";

export interface ConvertStats {
  /** Per legacy font: runs converted and characters changed. */
  fonts: Record<string, { runs: number; chars: number }>;
  /** List levels whose letter labels keep a legacy font, so Word may still ask for it. */
  pinnedListLevels: number;
  /** The legacy fonts those labels keep. */
  keptFonts: string[];
}

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

/** Sets a run's Latin fonts, creating w:rPr and w:rFonts where needed. */
function setRunFont(doc: Document, r: Element, font: string): void {
  let rpr = child(r, "rPr");
  if (!rpr) {
    rpr = doc.createElementNS(W, "w:rPr");
    r.insertBefore(rpr, r.firstChild);
  }
  let rf = child(rpr, "rFonts");
  if (!rf) {
    rf = doc.createElementNS(W, "w:rFonts");
    const rStyle = child(rpr, "rStyle"); // w:rStyle must come first
    rpr.insertBefore(rf, rStyle ? rStyle.nextSibling : rpr.firstChild);
  }
  rf.removeAttributeNS(W, "asciiTheme");
  rf.removeAttributeNS(W, "hAnsiTheme");
  rf.setAttributeNS(W, "w:ascii", font);
  rf.setAttributeNS(W, "w:hAnsi", font);
}

const FONT_SLOTS = ["ascii", "hAnsi", "cs", "eastAsia"];

/** Renames legacy fonts in a w:rFonts; returns whether anything changed. */
function renameLegacy(rf: Element, font: string): boolean {
  let changed = false;
  for (const slot of FONT_SLOTS) {
    const v = rf.getAttributeNS(W, slot);
    if (v && tableFor(v)) {
      rf.setAttributeNS(W, `w:${slot}`, font);
      changed = true;
    }
  }
  return changed;
}

export function convertDocx(bytes: Uint8Array, unicodeFont = DEFAULT_UNICODE_FONT): { bytes: Uint8Array; stats: ConvertStats } {
  const files = unzipSync(bytes);
  if (!files["word/document.xml"]) throw new Error("not a Word document: no word/document.xml");
  const fonts = fontResolver(files);
  const stats: ConvertStats = { fonts: {}, pinnedListLevels: 0, keptFonts: [] };
  const out: Zippable = { ...files };
  const write = (part: string, doc: Parameters<typeof serializeXml>[0] | string) => {
    const body = typeof doc === "string" ? doc : serializeXml(doc);
    out[part] = strToU8(body.startsWith("<?xml") ? body : XML_DECLARATION + body);
  };
  const labelUses: LabelUse[] = [];

  for (const [, part] of storyParts(files)) {
    if (!files[part]) continue;
    const xml = strFromU8(files[part]);
    const doc = parseXml(xml);
    let changed = false;

    const walk = (el: Element, pStyle: string | undefined): void => {
      if (isW(el, "p")) {
        pStyle = fonts.paragraphStyle(el);
        const level = fonts.listLevel(el, pStyle);
        const mark = fonts.markFont(el, pStyle);
        if (level && tableFor(mark)) labelUses.push({ ...level, font: mark });
      }
      if (isW(el, "r")) {
        const font = fonts.runFont(el, pStyle);
        const table = tableFor(font);
        const texts = children(el).filter((c) => isW(c, "t") || isW(c, "delText"));
        if (table && texts.length) {
          const s = (stats.fonts[font] ??= { runs: 0, chars: 0 });
          s.runs++;
          for (const t of texts) {
            const before = t.textContent ?? "";
            const after = convert(before, table);
            if (after !== before) {
              s.chars += [...before].filter((c, i) => [...after][i] !== c).length || 1;
              t.textContent = after;
            }
          }
          setRunFont(doc, el, unicodeFont);
          changed = true;
        }
      }
      for (const c of children(el)) {
        if (!(isW(c, "rPr") || isW(c, "pPr") || isW(c, "t") || isW(c, "instrText") || isW(c, "delText"))) walk(c, pStyle);
      }
    };
    walk(doc.documentElement!, undefined);
    for (const rf of Array.from(doc.getElementsByTagNameNS(W, "rFonts"))) {
      if (renameLegacy(rf, unicodeFont)) changed = true;
    }

    if (changed) write(part, doc);
  }

  let kept = new Set<string>();
  if (files["word/numbering.xml"]) {
    const n = convertNumbering(strFromU8(files["word/numbering.xml"]), labelUses, unicodeFont, renameLegacy);
    write("word/numbering.xml", n.xml);
    kept = n.kept;
    stats.pinnedListLevels = n.pinned;
    stats.keptFonts = [...kept];
  }
  // Word 2010 keeps a second copy of the styles in stylesWithEffects.xml.
  for (const part of ["word/styles.xml", "word/stylesWithEffects.xml"]) {
    if (!files[part]) continue;
    const doc = parseXml(strFromU8(files[part]));
    let changed = false;
    for (const rf of Array.from(doc.getElementsByTagNameNS(W, "rFonts"))) if (renameLegacy(rf, unicodeFont)) changed = true;
    if (changed) write(part, doc);
  }
  if (files["word/fontTable.xml"]) {
    const doc = parseXml(strFromU8(files["word/fontTable.xml"]));
    let changed = false;
    for (const f of children(doc.documentElement!, "font")) {
      const name = f.getAttributeNS(W, "name");
      if (name && tableFor(name) && !kept.has(name)) {
        doc.documentElement!.removeChild(f);
        changed = true;
      }
    }
    if (changed) write("word/fontTable.xml", doc);
  }
  return { bytes: zipSync(out), stats };
}
