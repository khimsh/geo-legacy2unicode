import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { readDocx } from "../src/docx/read.ts";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

function docx(parts: Record<string, string>): Uint8Array {
  return zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, strToU8(v)])));
}

const body = (inner: string) => `<w:document ${NS}><w:body>${inner}</w:body></w:document>`;
const run = (text: string, rpr = "") => `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const font = (name: string) => `<w:rFonts w:ascii="${name}" w:hAnsi="${name}"/>`;

const STYLES = `<w:styles ${NS}>
  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
  <w:style w:type="paragraph" w:styleId="Base"><w:rPr>${font("AcadNusx")}</w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Derived"><w:basedOn w:val="Base"/></w:style>
  <w:style w:type="character" w:styleId="Latin"><w:rPr>${font("Times New Roman")}</w:rPr></w:style>
</w:styles>`;
const THEME = `<a:theme ${NS}><a:themeElements><a:fontScheme>
  <a:majorFont><a:latin typeface="Cambria"/></a:majorFont>
  <a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
</a:fontScheme></a:themeElements></a:theme>`;

const fonts = (doc: ReturnType<typeof readDocx>) => doc.segments.map((s) => [s.font, s.text]);

describe("readDocx font resolution", () => {
  it("takes the run's own font first", () => {
    const d = readDocx(docx({ "word/document.xml": body(`<w:p>${run("saqarTvelo", font("AcadNusx"))}</w:p>`) }));
    expect(fonts(d)).toEqual([["AcadNusx", "saqarTvelo"]]);
  });

  it("follows the paragraph style's basedOn chain", () => {
    const xml = body(`<w:p><w:pPr><w:pStyle w:val="Derived"/></w:pPr>${run("Tavi")}</w:p>`);
    const d = readDocx(docx({ "word/document.xml": xml, "word/styles.xml": STYLES }));
    expect(fonts(d)).toEqual([["AcadNusx", "Tavi"]]);
  });

  it("lets a character style override the paragraph style", () => {
    const xml = body(`<w:p><w:pPr><w:pStyle w:val="Base"/></w:pPr>${run("da ")}${run("E. coli", '<w:rStyle w:val="Latin"/>')}</w:p>`);
    const d = readDocx(docx({ "word/document.xml": xml, "word/styles.xml": STYLES }));
    expect(fonts(d)).toEqual([["AcadNusx", "da "], ["Times New Roman", "E. coli"]]);
  });

  it("falls back to the document default, through the theme", () => {
    const d = readDocx(docx({ "word/document.xml": body(`<w:p>${run("x")}</w:p>`), "word/styles.xml": STYLES, "word/theme/theme1.xml": THEME }));
    expect(fonts(d)).toEqual([["Calibri", "x"]]);
  });

  it("falls back to Times New Roman when nothing names a font", () => {
    const d = readDocx(docx({ "word/document.xml": body(`<w:p>${run("x")}</w:p>`) }));
    expect(fonts(d)).toEqual([["Times New Roman", "x"]]);
  });
});

describe("readDocx text", () => {
  it("joins runs in one font within a paragraph, and splits at paragraphs", () => {
    const f = font("AcadNusx");
    const xml = body(`<w:p>${run("sare", f)}${run("zidento", f)}</w:p><w:p>${run("programa", f)}</w:p>`);
    expect(fonts(readDocx(docx({ "word/document.xml": xml })))).toEqual([
      ["AcadNusx", "sarezidento"],
      ["AcadNusx", "programa"],
    ]);
  });

  it("skips field codes and deleted text, keeps tabs and breaks", () => {
    const xml = body(
      `<w:p><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:delText>old</w:delText></w:r>` +
        `<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r></w:p>`,
    );
    expect(fonts(readDocx(docx({ "word/document.xml": xml })))).toEqual([["Times New Roman", "a\tb\nc"]]);
  });

  it("reports w:sym characters under their symbol font", () => {
    const xml = body(`<w:p><w:r><w:sym w:font="Symbol" w:char="F0B7"/></w:r></w:p>`);
    expect(fonts(readDocx(docx({ "word/document.xml": xml })))).toEqual([["Symbol (w:sym)", ""]]);
  });

  it("reads headers, footers, footnotes, endnotes and comments", () => {
    const para = (t: string) => `<w:p>${run(t)}</w:p>`;
    const d = readDocx(
      docx({
        "word/document.xml": body(para("body")),
        "word/header1.xml": `<w:hdr ${NS}>${para("head")}</w:hdr>`,
        "word/footer2.xml": `<w:ftr ${NS}>${para("foot")}</w:ftr>`,
        "word/footnotes.xml": `<w:footnotes ${NS}><w:footnote>${para("fn")}</w:footnote></w:footnotes>`,
        "word/endnotes.xml": `<w:endnotes ${NS}><w:endnote>${para("en")}</w:endnote></w:endnotes>`,
        "word/comments.xml": `<w:comments ${NS}><w:comment>${para("cm")}</w:comment></w:comments>`,
      }),
    );
    expect(d.segments.map((s) => [s.story, s.text])).toEqual([
      ["main", "body"],
      ["comments", "cm"],
      ["endnotes", "en"],
      ["footer", "foot"],
      ["footnotes", "fn"],
      ["header", "head"],
    ]);
  });
});
