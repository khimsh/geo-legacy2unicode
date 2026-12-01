import { existsSync, readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { beforeAll, describe, expect, it } from "vitest";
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
  });

  it("renames legacy fonts in the styles", () => {
    const styles = strFromU8(unzipSync(bytes)["word/styles.xml"]!);
    expect(styles).not.toContain("AcadNusx");
    expect(styles).toContain('w:ascii="Sylfaen"');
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

  describe("list labels", () => {
    const lvl = (ilvl: number, fmt: string, text: string, rpr = "") =>
      `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/>${rpr}</w:lvl>`;
    const numbering =
      `<w:numbering ${NS}><w:abstractNum w:abstractNumId="0">` +
      lvl(0, "lowerLetter", "%1)") +
      lvl(1, "decimal", "%2_") +
      lvl(2, "bullet", "•", `<w:rPr>${font("Symbol")}</w:rPr>`) +
      `</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    const para = (ilvl: number, mark: string) =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr><w:rPr>${font(mark)}</w:rPr></w:pPr>` +
      `<w:r><w:rPr>${font(mark)}</w:rPr><w:t>teqsti</w:t></w:r></w:p>`;
    const input = docx({
      "word/document.xml": body(para(0, "AcadNusx") + para(1, "AcadNusx") + para(2, "AcadNusx")),
      "word/numbering.xml": numbering,
      "word/fontTable.xml": `<w:fonts ${NS}><w:font w:name="AcadNusx"/><w:font w:name="Times New Roman"/></w:fonts>`,
    });
    const r = convertDocx(input);
    const files = unzipSync(r.bytes);
    const out = strFromU8(files["word/numbering.xml"]!);

    it("keep the legacy font on levels that number with letters, so ა) stays ა)", () => {
      expect(out).toContain('<w:lvlText w:val="%1)"/><w:rPr><w:rFonts w:ascii="AcadNusx" w:hAnsi="AcadNusx"/></w:rPr>');
      expect(r.stats).toMatchObject({ pinnedListLevels: 1, keptFonts: ["AcadNusx"] });
    });

    it("convert the literal characters of other labels and leave their font to the paragraph", () => {
      expect(out).toContain('<w:lvlText w:val="%2–"/>');
      expect(out.match(/AcadNusx/g)).toHaveLength(2); // only the pinned level
    });

    it("keep a font in the font table only while a label still uses it", () => {
      expect(strFromU8(files["word/fontTable.xml"]!)).toContain("AcadNusx");
      const plain = convertDocx(docx({ "word/document.xml": body(para(1, "AcadNusx")), "word/numbering.xml": numbering, "word/fontTable.xml": `<w:fonts ${NS}><w:font w:name="AcadNusx"/></w:fonts>` }));
      expect(strFromU8(unzipSync(plain.bytes)["word/fontTable.xml"]!)).not.toContain("AcadNusx");
    });
  });

  it("counts what it converted", () => {
    expect(stats.fonts["AcadNusx"]!.runs).toBe(3);
  });
});

const SAMPLE_DOC = "samples/20250320030018-ორთოდონტია.doc";

describe.skipIf(!existsSync(SAMPLE_DOC))("convertFile on a .doc", () => {
  // Read in beforeAll: a skipped describe's body still runs while tests are collected.
  let r: ReturnType<typeof convertFile>;
  beforeAll(() => {
    r = convertFile(new Uint8Array(readFileSync(SAMPLE_DOC)));
  });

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
