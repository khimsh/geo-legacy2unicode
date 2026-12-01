/** What the page does with a file: the converted .docx, a preview, and what was found. */

import { convert, tableFor } from "./core/tables.ts";
import { readDoc } from "./doc/read.ts";
import { DEFAULT_UNICODE_FONT, convertDocx } from "./docx/convert.ts";
import { readDocx } from "./docx/read.ts";
import { writeDocx, type OutHeading, type OutParagraph } from "./docx/write.ts";
import { STORY_NAMES } from "./labels.ts";
import type { ReadDocument, Segment, Story } from "./model.ts";

export interface PreviewRun {
  text: string;
  original: string;
  /** True when the run was in a legacy font and its text changed. */
  changed: boolean;
}

export interface PreviewParagraph {
  story: Story;
  runs: PreviewRun[];
}

export interface FontCount {
  font: string;
  chars: number;
  legacy: boolean;
}

export interface FileResult {
  format: "docx" | "doc";
  output: Uint8Array;
  preview: PreviewParagraph[];
  fonts: FontCount[];
  /** Characters in legacy fonts. Zero means there was nothing to convert. */
  legacyChars: number;
}

function preview(segments: Segment[]): PreviewParagraph[] {
  const out: PreviewParagraph[] = [];
  let last: { story: Story; paragraph: number } | undefined;
  for (const s of segments) {
    if (!last || last.story !== s.story || last.paragraph !== s.paragraph) {
      out.push({ story: s.story, runs: [] });
      last = s;
    }
    const table = tableFor(s.font);
    const text = table ? convert(s.text, table) : s.text;
    out.at(-1)!.runs.push({ text, original: s.text, changed: text !== s.text });
  }
  return out;
}

function fontCounts(doc: ReadDocument): FontCount[] {
  const m = new Map<string, number>();
  for (const s of doc.segments) m.set(s.font, (m.get(s.font) ?? 0) + s.text.replace(/\s/g, "").length);
  return [...m]
    .filter(([, n]) => n > 0)
    .map(([font, chars]) => ({ font, chars, legacy: Boolean(tableFor(font)) }))
    .sort((a, b) => b.chars - a.chars);
}

/** Fonts every Windows and Mac computer has; other fonts in a .doc become the Unicode font. */
const COMMON_FONTS = new Set(["Times New Roman", "Arial", "Calibri", "Cambria", "Courier New", "Georgia", "Tahoma", "Verdana", "Symbol"]);

/** A .doc's text as a new .docx: legacy-font runs converted and set in the Unicode font. */
function docToDocx(doc: ReadDocument, unicodeFont: string): Uint8Array {
  const paragraphs: (OutParagraph | OutHeading)[] = [];
  let last: { story: Story; paragraph: number } | undefined;
  for (const s of doc.segments) {
    if (last?.story !== s.story && s.story !== "main") paragraphs.push({ heading: STORY_NAMES[s.story] });
    if (!last || last.story !== s.story || last.paragraph !== s.paragraph) paragraphs.push([]);
    last = s;
    const table = tableFor(s.font);
    const font = !table && COMMON_FONTS.has(s.font) ? s.font : unicodeFont;
    (paragraphs.at(-1) as OutParagraph).push({ text: table ? convert(s.text, table) : s.text, font });
  }
  return writeDocx(paragraphs, unicodeFont);
}

/** Why a file couldn't be converted, for the page to explain. */
export class ConvertError extends Error {
  constructor(
    readonly code: "not-word" | "encrypted",
    message: string,
  ) {
    super(message);
  }
}

function read(bytes: Uint8Array): ReadDocument {
  const isZip = bytes[0] === 0x50 && bytes[1] === 0x4b;
  const isOle = bytes[0] === 0xd0 && bytes[1] === 0xcf;
  if (!isZip && !isOle) throw new ConvertError("not-word", "not a .docx or .doc file");
  let doc: ReadDocument;
  try {
    doc = isZip ? readDocx(bytes) : readDoc(bytes);
  } catch (e) {
    // A password-protected .docx is an OLE file with an EncryptedPackage stream, not a .doc.
    if (isOle && e instanceof Error && /no WordDocument/.test(e.message)) throw new ConvertError("encrypted", e.message);
    throw new ConvertError("not-word", e instanceof Error ? e.message : String(e));
  }
  if (doc.notes.some((n) => n.startsWith("encrypted"))) throw new ConvertError("encrypted", "password-protected .doc");
  return doc;
}

export function convertFile(bytes: Uint8Array, unicodeFont = DEFAULT_UNICODE_FONT): FileResult {
  const doc = read(bytes);
  const isZip = doc.format === "docx";
  const fonts = fontCounts(doc);
  const output = isZip ? convertDocx(bytes, unicodeFont).bytes : docToDocx(doc, unicodeFont);
  return {
    format: doc.format,
    output,
    preview: preview(doc.segments),
    fonts,
    legacyChars: fonts.filter((f) => f.legacy).reduce((n, f) => n + f.chars, 0),
  };
}
