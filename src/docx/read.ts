/**
 * Reads the text of a .docx with the font each run is set in.
 *
 * Fonts are resolved the way Word does for Latin characters (w:ascii): the
 * run, its character style, the paragraph style and its basedOn chain, the
 * document defaults, then the theme fonts those may point to. Table styles
 * and numbering are not followed yet.
 */

import { DOMParser, type Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";
import { SegmentBuilder, type ReadDocument, type Story } from "../model.ts";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";

/** Word's font when nothing in the document names one. */
const WORD_DEFAULT_FONT = "Times New Roman";

function parse(xml: string): Element {
  return new DOMParser().parseFromString(xml, "text/xml").documentElement!;
}

function children(el: Element, name?: string): Element[] {
  const out: Element[] = [];
  for (let n = el.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1 && (!name || ((n as Element).namespaceURI === W && (n as Element).localName === name))) {
      out.push(n as Element);
    }
  }
  return out;
}

function child(el: Element | undefined, ...path: string[]): Element | undefined {
  for (const name of path) {
    if (!el) return undefined;
    el = children(el, name)[0];
  }
  return el;
}

function attr(el: Element | undefined, name: string): string | undefined {
  return el?.getAttributeNS(W, name) ?? undefined;
}

function isW(el: Element, name: string): boolean {
  return el.namespaceURI === W && el.localName === name;
}

/** Story parts other than the main document, in the order they're listed. */
const PART = /^word\/(header|footer)\d*\.xml$|^word\/(footnotes|endnotes|comments)\.xml$/;

export function readDocx(bytes: Uint8Array): ReadDocument {
  const files = unzipSync(bytes);
  const text = (name: string) => (files[name] ? strFromU8(files[name]) : undefined);

  const theme: Record<string, string> = {};
  const themeXml = text("word/theme/theme1.xml");
  if (themeXml) {
    const t = parse(themeXml);
    for (const kind of ["major", "minor"]) {
      const latin = t.getElementsByTagNameNS(A, `${kind}Font`)[0]?.getElementsByTagNameNS(A, "latin")[0];
      const face = latin?.getAttribute("typeface");
      if (face) theme[kind] = face;
    }
  }

  const fontOf = (rpr: Element | undefined): string | undefined => {
    const rf = child(rpr, "rFonts");
    if (!rf) return undefined;
    const th = attr(rf, "asciiTheme");
    if (th) return theme[th.startsWith("major") ? "major" : "minor"] ?? `theme:${th}`;
    return attr(rf, "ascii") || undefined;
  };

  const styles = new Map<string, { font?: string; basedOn?: string }>();
  const defaultStyle: Record<string, string> = {};
  let docDefault: string | undefined;
  const stylesXml = text("word/styles.xml");
  if (stylesXml) {
    const s = parse(stylesXml);
    docDefault = fontOf(child(s, "docDefaults", "rPrDefault", "rPr"));
    for (const st of children(s, "style")) {
      const id = attr(st, "styleId");
      if (!id) continue;
      styles.set(id, { font: fontOf(child(st, "rPr")), basedOn: attr(child(st, "basedOn"), "val") });
      const type = attr(st, "type");
      if (type && ["1", "true"].includes(attr(st, "default") ?? "")) defaultStyle[type] = id;
    }
  }
  docDefault ??= WORD_DEFAULT_FONT;

  const styleFont = (id: string | undefined): string | undefined => {
    const seen = new Set<string>();
    while (id && !seen.has(id)) {
      seen.add(id);
      const st = styles.get(id);
      if (st?.font) return st.font;
      id = st?.basedOn;
    }
    return undefined;
  };

  const parts: [Story, string][] = [["main", "word/document.xml"]];
  for (const name of Object.keys(files).sort()) {
    const m = PART.exec(name);
    if (m) parts.push([(m[1] ?? m[2]) as Story, name]);
  }

  const out = new SegmentBuilder();
  const SKIP = new Set(["t", "instrText", "delText", "rPr", "pPr"]);

  for (const [story, part] of parts) {
    const xml = text(part);
    if (!xml) continue;

    const walk = (el: Element, pStyle: string | undefined): void => {
      if (isW(el, "p")) {
        pStyle = attr(child(el, "pPr", "pStyle"), "val") ?? defaultStyle["paragraph"];
        out.paragraph();
      }
      if (isW(el, "r")) {
        const rpr = child(el, "rPr");
        const rStyle = attr(child(rpr, "rStyle"), "val") ?? defaultStyle["character"];
        const font = fontOf(rpr) ?? styleFont(rStyle) ?? styleFont(pStyle) ?? docDefault!;
        let t = "";
        for (const c of children(el)) {
          if (c.namespaceURI !== W) continue;
          switch (c.localName) {
            case "t":
              t += c.textContent ?? "";
              break;
            case "tab":
              t += "\t";
              break;
            case "br":
            case "cr":
              t += "\n";
              break;
            case "noBreakHyphen":
              t += "-";
              break;
            case "sym": {
              const code = parseInt(attr(c, "char") ?? "3F", 16);
              out.addSeparate(story, `${attr(c, "font") ?? "?"} (w:sym)`, String.fromCodePoint(code));
              break;
            }
          }
        }
        out.add(story, font, t);
      }
      for (const c of children(el)) {
        if (!(c.namespaceURI === W && SKIP.has(c.localName!))) walk(c, pStyle);
      }
    };
    walk(parse(xml), undefined);
  }
  return { format: "docx", segments: out.segments, notes: [] };
}
