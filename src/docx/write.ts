/**
 * Writes a minimal .docx from paragraphs of text runs. Used for .doc files,
 * whose text (but not formatting) is carried over.
 */

import { strToU8, zipSync } from "fflate";

export interface OutRun {
  text: string;
  font: string;
}

export type OutParagraph = OutRun[];

const escape = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Strips characters XML 1.0 can't hold (control codes other than tab and newlines). */
const clean = (s: string) => s.replace(/[\u0000-\u0008\u000C\u000E-\u001F￾￿]/g, "");

function runXml({ text, font }: OutRun): string {
  const f = escape(font);
  const rpr = `<w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/></w:rPr>`;
  const parts = clean(text)
    .split(/(\t|\n|\r|\u000B)/)
    .filter(Boolean)
    .map((p) => (p === "\t" ? "<w:tab/>" : /[\n\r\u000B]/.test(p) ? "<w:br/>" : `<w:t xml:space="preserve">${escape(p)}</w:t>`));
  return `<w:r>${rpr}${parts.join("")}</w:r>`;
}

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`;

const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;

const DOC_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`;

function styles(font: string): string {
  const f = escape(font);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/><w:sz w:val="24"/><w:lang w:val="ka-GE"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style></w:styles>`;
}

/** A paragraph marked as a heading, for labels such as "Footnotes". */
export interface OutHeading {
  heading: string;
}

export function writeDocx(paragraphs: (OutParagraph | OutHeading)[], defaultFont: string): Uint8Array {
  const body = paragraphs
    .map((p) =>
      "heading" in p
        ? `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>${runXml({ text: p.heading, font: defaultFont })}</w:p>`
        : `<w:p>${p.map(runXml).join("")}</w:p>`,
    )
    .join("");
  const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  return zipSync({
    "[Content_Types].xml": strToU8(CONTENT_TYPES),
    "_rels/.rels": strToU8(RELS),
    "word/document.xml": strToU8(document),
    "word/_rels/document.xml.rels": strToU8(DOC_RELS),
    "word/styles.xml": strToU8(styles(defaultFont)),
  });
}
