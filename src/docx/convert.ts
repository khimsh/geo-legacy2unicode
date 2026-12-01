/**
 * Converts a .docx: the text of every run set in a legacy font becomes
 * Unicode, and the run is set to a Unicode font. Everything else in the
 * package is left byte for byte.
 *
 * Covered: the main document, headers, footers, footnotes, endnotes and
 * comments, including text boxes and tracked deletions. In those parts every
 * other mention of a legacy font (paragraph marks, the w:cs and w:eastAsia
 * slots) is renamed too, so Word doesn't ask for a font no text uses. Styles are left
 * as they are, so automatic list labels keep their font: in a legacy font,
 * Word's "a)" shows as "ა)", and a Unicode font would turn it back into "a)".
 */

import type { Document, Element } from "@xmldom/xmldom";
import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from "fflate";
import { convert, tableFor } from "../core/tables.ts";
import { fontResolver, storyParts } from "./read.ts";
import { W, child, children, isW, parseXml, serializeXml } from "./xml.ts";

export const DEFAULT_UNICODE_FONT = "Sylfaen";

export interface ConvertStats {
  /** Per legacy font: runs converted and characters changed. */
  fonts: Record<string, { runs: number; chars: number }>;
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
  const stats: ConvertStats = { fonts: {} };
  const out: Zippable = { ...files };

  for (const [, part] of storyParts(files)) {
    if (!files[part]) continue;
    const xml = strFromU8(files[part]);
    const doc = parseXml(xml);
    let changed = false;

    const walk = (el: Element, pStyle: string | undefined): void => {
      if (isW(el, "p")) pStyle = fonts.paragraphStyle(el);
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

    if (changed) {
      const body = serializeXml(doc);
      out[part] = strToU8(body.startsWith("<?xml") ? body : XML_DECLARATION + body);
    }
  }
  return { bytes: zipSync(out), stats };
}
