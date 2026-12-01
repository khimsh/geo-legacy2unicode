import { existsSync, readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { convertFile } from "../src/convert.ts";
import { convertDocx } from "../src/docx/convert.ts";
import { readDocx } from "../src/docx/read.ts";

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const body = (inner: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${inner}</w:body></w:document>`;
const font = (name: string) => `<w:rFonts w:ascii="${name}" w:hAnsi="${name}"/>`;
const docx = (parts: Record<string, string>) => zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, strToU8(v)])));
const STYLES = `<w:styles ${NS}><w:style w:type="paragraph" w:styleId="Geo"><w:rPr>${font("AcadNusx")}</w:rPr></w:style></w:styles>`;

describe("convertDocx", () => {
  const input = docx({
    "word/document.xml": body(
      `<w:p><w:r><w:rPr><w:b/>${font("AcadNusx")}</w:rPr><w:t>saqarTvelo </w:t></w:r>` +
        `<w:r><w:rPr>${font("Times New Roman")}</w:rPr><w:t>E. coli</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Geo"/></w:pPr><w:r><w:t>Mmuxli</w:t></w:r></w:p>`,
    ),
    "word/styles.xml": STYLES,
    "word/footer1.xml": `<w:ftr ${NS}><w:p><w:r><w:rPr>${font("AcadNusx")}</w:rPr><w:t>gverdi</w:t></w:r></w:p></w:ftr>`,
    "word/media/image1.png": "not really a png",
  });
  const { bytes, stats } = convertDocx(input);
  const out = readDocx(bytes);

  it("converts legacy-font runs and sets them to Sylfaen", () => {
    expect(out.segments.map((s) => [s.story, s.font, s.text])).toEqual([
      ["main", "Sylfaen", "საქართველო "],
      ["main", "Times New Roman", "E. coli"],
      ["main", "Sylfaen", "მუხლი"],
      ["footer", "Sylfaen", "გვერდი"],
    ]);
  });

  it("keeps the run's other formatting, with w:rFonts in schema order", () => {
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect(xml).toContain('<w:rPr><w:b/><w:rFonts w:ascii="Sylfaen" w:hAnsi="Sylfaen"/></w:rPr>');
    expect(xml).toMatch(/^<\?xml/);
  });

  it("leaves other parts byte for byte", () => {
    expect(strFromU8(unzipSync(bytes)["word/media/image1.png"]!)).toBe("not really a png");
    expect(strFromU8(unzipSync(bytes)["word/styles.xml"]!)).toBe(STYLES);
  });

  it("renames legacy fonts on paragraph marks and other font slots too", () => {
    const marked = docx({
      "word/document.xml": body(
        `<w:p><w:pPr><w:rPr>${font("AcadNusx")}</w:rPr></w:pPr>` +
          `<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="AcadNusx"/></w:rPr><w:t>E. coli</w:t></w:r></w:p>`,
      ),
    });
    const xml = strFromU8(unzipSync(convertDocx(marked).bytes)["word/document.xml"]!);
    expect(xml).not.toContain("AcadNusx");
    expect(readDocx(convertDocx(marked).bytes).segments[0]).toMatchObject({ font: "Times New Roman", text: "E. coli" });
  });

  it("counts what it converted", () => {
    expect(stats.fonts["AcadNusx"]!.runs).toBe(3);
  });
});

const SAMPLE_DOC = "samples/20250320030018-ორთოდონტია.doc";

describe.skipIf(!existsSync(SAMPLE_DOC))("convertFile on a .doc", () => {
  const r = convertFile(new Uint8Array(readFileSync(SAMPLE_DOC)));

  it("writes a .docx with the converted text and the Latin text in its own font", () => {
    expect(r.format).toBe("doc");
    const back = readDocx(r.output);
    const text = back.segments.map((s) => s.text).join("");
    expect(text).toContain("სარეზიდენტო პროგრამა");
    expect(back.segments.find((s) => s.text.includes("Contemporary Orthodontics"))?.font).toBe("Times New Roman");
  });

  it("names only fonts every computer has", () => {
    const fonts = new Set(readDocx(r.output).segments.map((s) => s.font));
    expect([...fonts].sort()).toEqual(["Sylfaen", "Times New Roman"]);
  });

  it("previews the change", () => {
    const run = r.preview.flatMap((p) => p.runs).find((x) => x.changed)!;
    expect(run.original).not.toBe(run.text);
    expect(r.legacyChars).toBe(19853);
  });
});
