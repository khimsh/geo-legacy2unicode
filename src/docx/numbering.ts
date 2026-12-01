/**
 * List labels ("ა)", "1.", "•") in word/numbering.xml.
 *
 * Word draws a label in its level's font, or else in the font of the
 * paragraph's mark. When that font was a legacy one, the label showed
 * Georgian: lowerLetter's "a)" appeared as "ა)". Literal characters in the
 * label can be converted like any text, but generated letters can't (Word
 * has no Georgian letter numbering), so those levels keep the legacy font,
 * set on the level itself. Every other legacy font name becomes the Unicode
 * font.
 */

import type { Element } from "@xmldom/xmldom";
import { convert, tableFor } from "../core/tables.ts";
import { W, attr, child, children, parseXml, serializeXml } from "./xml.ts";

/** A paragraph's list level, and the legacy font of its mark. */
export interface LabelUse {
  numId: string;
  ilvl: string;
  font: string;
}

/** Formats whose labels are letters or words, which the legacy font drew as Georgian. */
const LETTER_FORMATS = new Set(["lowerLetter", "upperLetter", "lowerRoman", "upperRoman", "ordinal", "cardinalText", "ordinalText"]);

export interface NumberingResult {
  xml: string;
  /** Legacy fonts still used by labels, so the font table keeps them. */
  kept: Set<string>;
  /** Levels whose labels keep a legacy font, and levels whose literal text was converted. */
  pinned: number;
  converted: number;
}

function setFont(lvl: Element, font: string): void {
  const doc = lvl.ownerDocument!;
  let rpr = child(lvl, "rPr");
  if (!rpr) {
    rpr = doc.createElementNS(W, "w:rPr");
    lvl.appendChild(rpr); // w:rPr is the last child of w:lvl
  }
  let rf = child(rpr, "rFonts");
  if (!rf) {
    rf = doc.createElementNS(W, "w:rFonts");
    rpr.insertBefore(rf, rpr.firstChild);
  }
  rf.removeAttributeNS(W, "asciiTheme");
  rf.removeAttributeNS(W, "hAnsiTheme");
  rf.setAttributeNS(W, "w:ascii", font);
  rf.setAttributeNS(W, "w:hAnsi", font);
}

/** Converts the characters of a lvlText outside its %1, %2… placeholders. */
function convertLevelText(text: string, font: string): string {
  const table = tableFor(font)!;
  return text
    .split(/(%[1-9])/)
    .map((part) => (/^%[1-9]$/.test(part) ? part : convert(part, table)))
    .join("");
}

export function convertNumbering(xml: string, uses: LabelUse[], unicodeFont: string, renameLegacy: (rf: Element, font: string) => boolean): NumberingResult {
  const doc = parseXml(xml);
  const root = doc.documentElement!;

  const abstractLevels = new Map<string, Map<string, Element>>();
  for (const a of children(root, "abstractNum")) {
    const levels = new Map<string, Element>();
    for (const lvl of children(a, "lvl")) levels.set(attr(lvl, "ilvl") ?? "0", lvl);
    abstractLevels.set(attr(a, "abstractNumId") ?? "", levels);
  }
  const levelFor = new Map<string, (ilvl: string) => Element | undefined>();
  for (const num of children(root, "num")) {
    const abstract = abstractLevels.get(attr(child(num, "abstractNumId"), "val") ?? "");
    const overrides = new Map<string, Element>();
    for (const o of children(num, "lvlOverride")) {
      const lvl = child(o, "lvl");
      if (lvl) overrides.set(attr(o, "ilvl") ?? "0", lvl);
    }
    levelFor.set(attr(num, "numId") ?? "", (ilvl) => overrides.get(ilvl) ?? abstract?.get(ilvl));
  }

  const kept = new Set<string>();
  const pinnedLevels = new Set<Element>();
  const done = new Set<Element>();
  let converted = 0;
  for (const use of uses) {
    const lvl = levelFor.get(use.numId)?.(use.ilvl);
    if (!lvl || done.has(lvl)) continue;
    done.add(lvl);
    const own = attr(child(lvl, "rPr", "rFonts"), "ascii");
    const font = own ?? use.font;
    if (!tableFor(font)) continue;

    const lvlText = child(lvl, "lvlText");
    const before = attr(lvlText, "val");
    if (lvlText && before) {
      const after = convertLevelText(before, font);
      if (after !== before) {
        lvlText.setAttributeNS(W, "w:val", after);
        converted++;
      }
    }
    if (LETTER_FORMATS.has(attr(child(lvl, "numFmt"), "val") ?? "")) {
      setFont(lvl, font);
      pinnedLevels.add(lvl);
      kept.add(font);
    }
  }

  for (const rf of Array.from(doc.getElementsByTagNameNS(W, "rFonts"))) {
    let el: Element | null = rf;
    while (el && !(el.namespaceURI === W && el.localName === "lvl")) el = el.parentNode as Element | null;
    if (!el || !pinnedLevels.has(el)) renameLegacy(rf, unicodeFont);
  }
  return { xml: serializeXml(doc), kept, pinned: pinnedLevels.size, converted };
}
