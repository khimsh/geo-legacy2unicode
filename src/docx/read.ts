/** Reads the text of a .docx with the font each run is set in (see fonts.ts). */

import type { Element } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";
import { SegmentBuilder, type ReadDocument, type Story } from "../model.ts";
import { FontResolver, STORY_PART } from "./fonts.ts";
import { W, attr, children, isW, parseXml } from "./xml.ts";

const SKIP = new Set(["t", "instrText", "delText", "rPr", "pPr"]);

/** The text a run shows, with tabs and breaks. */
export function runText(r: Element): string {
  let t = "";
  for (const c of children(r)) {
    if (c.namespaceURI !== W) continue;
    if (c.localName === "t") t += c.textContent ?? "";
    else if (c.localName === "tab") t += "\t";
    else if (c.localName === "br" || c.localName === "cr") t += "\n";
    else if (c.localName === "noBreakHyphen") t += "-";
  }
  return t;
}

/** Story parts of a .docx in reading order: main document first. */
export function storyParts(files: Record<string, Uint8Array>): [Story, string][] {
  const parts: [Story, string][] = [["main", "word/document.xml"]];
  for (const name of Object.keys(files).sort()) {
    const m = STORY_PART.exec(name);
    if (m) parts.push([(m[1] ?? m[2]) as Story, name]);
  }
  return parts;
}

export function fontResolver(files: Record<string, Uint8Array>): FontResolver {
  const text = (name: string) => (files[name] ? strFromU8(files[name]) : undefined);
  return new FontResolver(text("word/styles.xml"), text("word/theme/theme1.xml"));
}

export function readDocx(bytes: Uint8Array): ReadDocument {
  const files = unzipSync(bytes);
  if (!files["word/document.xml"]) throw new Error("not a Word document: no word/document.xml");
  const fonts = fontResolver(files);
  const out = new SegmentBuilder();

  for (const [story, part] of storyParts(files)) {
    if (!files[part]) continue;
    const walk = (el: Element, pStyle: string | undefined): void => {
      if (isW(el, "p")) {
        pStyle = fonts.paragraphStyle(el);
        out.paragraph();
      }
      if (isW(el, "r")) {
        for (const c of children(el, "sym")) {
          const code = parseInt(attr(c, "char") ?? "3F", 16);
          out.addSeparate(story, `${attr(c, "font") ?? "?"} (w:sym)`, String.fromCodePoint(code));
        }
        out.add(story, fonts.runFont(el, pStyle), runText(el));
      }
      for (const c of children(el)) {
        if (!(c.namespaceURI === W && SKIP.has(c.localName!))) walk(c, pStyle);
      }
    };
    walk(parseXml(strFromU8(files[part])).documentElement!, undefined);
  }
  return { format: "docx", segments: out.segments, notes: [] };
}
