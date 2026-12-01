/**
 * Which font a .docx run's Latin text is set in, resolved the way Word does
 * for w:ascii: the run, its character style, the paragraph style and its
 * basedOn chain, the document defaults, then the theme fonts those may point
 * to. Table styles and numbering are not followed.
 */

import type { Element } from "@xmldom/xmldom";
import { A, attr, child, children, parseXml } from "./xml.ts";

/** Word's font when nothing in the document names one. */
const WORD_DEFAULT_FONT = "Times New Roman";

export class FontResolver {
  private readonly theme: Record<string, string> = {};
  private readonly styles = new Map<string, { font?: string; basedOn?: string; numId?: string; ilvl?: string }>();
  private readonly defaultStyle: Record<string, string> = {};
  private readonly docDefault: string;

  constructor(stylesXml: string | undefined, themeXml: string | undefined) {
    if (themeXml) {
      const t = parseXml(themeXml);
      for (const kind of ["major", "minor"]) {
        const latin = t.getElementsByTagNameNS(A, `${kind}Font`)[0]?.getElementsByTagNameNS(A, "latin")[0];
        const face = latin?.getAttribute("typeface");
        if (face) this.theme[kind] = face;
      }
    }
    let docDefault: string | undefined;
    if (stylesXml) {
      const s = parseXml(stylesXml).documentElement!;
      docDefault = this.fontOf(child(s, "docDefaults", "rPrDefault", "rPr"));
      for (const st of children(s, "style")) {
        const id = attr(st, "styleId");
        if (!id) continue;
        const numPr = child(st, "pPr", "numPr");
        this.styles.set(id, {
          font: this.fontOf(child(st, "rPr")),
          basedOn: attr(child(st, "basedOn"), "val"),
          numId: attr(child(numPr, "numId"), "val"),
          ilvl: attr(child(numPr, "ilvl"), "val"),
        });
        const type = attr(st, "type");
        if (type && ["1", "true"].includes(attr(st, "default") ?? "")) this.defaultStyle[type] = id;
      }
    }
    this.docDefault = docDefault ?? WORD_DEFAULT_FONT;
  }

  /** The font a w:rPr names directly, if any. */
  fontOf(rpr: Element | undefined): string | undefined {
    const rf = child(rpr, "rFonts");
    if (!rf) return undefined;
    const th = attr(rf, "asciiTheme");
    if (th) return this.theme[th.startsWith("major") ? "major" : "minor"] ?? `theme:${th}`;
    return attr(rf, "ascii");
  }

  styleFont(id: string | undefined): string | undefined {
    const seen = new Set<string>();
    while (id && !seen.has(id)) {
      seen.add(id);
      const st = this.styles.get(id);
      if (st?.font) return st.font;
      id = st?.basedOn;
    }
    return undefined;
  }

  /** The paragraph style a w:p uses. */
  paragraphStyle(p: Element): string | undefined {
    return attr(child(p, "pPr", "pStyle"), "val") ?? this.defaultStyle["paragraph"];
  }

  /** The font of a paragraph's mark, which Word also uses for its list label. */
  markFont(p: Element, pStyle: string | undefined): string {
    return this.fontOf(child(p, "pPr", "rPr")) ?? this.styleFont(pStyle) ?? this.docDefault;
  }

  /** The list a paragraph belongs to, set on the paragraph or by its style. */
  listLevel(p: Element, pStyle: string | undefined): { numId: string; ilvl: string } | undefined {
    const numPr = child(p, "pPr", "numPr");
    let numId = attr(child(numPr, "numId"), "val");
    let ilvl = attr(child(numPr, "ilvl"), "val");
    const seen = new Set<string>();
    for (let id = pStyle; id && !seen.has(id) && (!numId || !ilvl); id = this.styles.get(id)?.basedOn) {
      seen.add(id);
      numId ??= this.styles.get(id)?.numId;
      ilvl ??= this.styles.get(id)?.ilvl;
    }
    return numId && numId !== "0" ? { numId, ilvl: ilvl ?? "0" } : undefined;
  }

  /** The font of a w:r inside a paragraph of style pStyle. */
  runFont(r: Element, pStyle: string | undefined): string {
    const rpr = child(r, "rPr");
    const rStyle = attr(child(rpr, "rStyle"), "val") ?? this.defaultStyle["character"];
    return this.fontOf(rpr) ?? this.styleFont(rStyle) ?? this.styleFont(pStyle) ?? this.docDefault;
  }
}

/** Story parts besides the main document. */
export const STORY_PART = /^word\/(header|footer)\d*\.xml$|^word\/(footnotes|endnotes|comments)\.xml$/;
