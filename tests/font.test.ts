/**
 * The tables checked against the fonts that use them: every character a
 * table maps must draw a glyph in the font, and the characters it drops must
 * be exactly the printable keys the font leaves blank. Each font's tests skip
 * when its file (in fonts/, not in git) is missing.
 */

import { existsSync, readFileSync } from "node:fs";
import opentype from "opentype.js";
import { describe, expect, it } from "vitest";
import { TABLES, tableFor } from "../src/core/tables.ts";

const FONTS: { file: string; name: string; table: string; blankButMapped?: string }[] = [
  { file: "acadnusx", name: "AcadNusx", table: "acadnusx" },
  { file: "acadmtavr", name: "AcadMtavr", table: "acadnusx" },
  { file: "grigolia", name: "Grigolia", table: "acadnusx" },
  { file: "litnusx", name: "LitNusx", table: "acadnusx" },
  { file: "litmtavrps", name: "LitMtavrPS", table: "acadnusx" },
  { file: "geo-times", name: "Geo_Times", table: "geo-latin1" },
  { file: "spacademi", name: "SPAcademi", table: "geo-latin1" },
  // Has no glyphs for the archaic letters; mapping them anyway is harmless.
  { file: "geo-academiuri", name: "Geo_Academiuri", table: "geo-latin1", blankButMapped: "ÇÎÕâå" },
  { file: "aaacademiury_bold", name: "AAAcademiury", table: "aaacademiury" },
  { file: "G&G_LiterM Normal", name: "G&G_LiterM", table: "gg-literm" },
];

const PRINTABLE = [...Array.from({ length: 0x7f - 0x21 }, (_, i) => String.fromCharCode(0x21 + i)), "…"];

describe.each(FONTS)("$name against the $table table", ({ file, name, table: tableName, blankButMapped = "" }) => {
  const path = `fonts/${file}.ttf`;
  if (!existsSync(path)) {
    it.skip(`needs ${path}`);
    return;
  }
  const bytes = readFileSync(path);
  const font = opentype.parse(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
  const draws = (c: string) => font.hasChar(c) && font.charToGlyph(c).path.commands.length > 0;
  const table = TABLES[tableName]!;

  it("is the table chosen for this font name", () => {
    expect(tableFor(name)).toBe(table);
  });

  it("drops exactly the printable keys the font leaves blank", () => {
    const blank = PRINTABLE.filter((c) => font.hasChar(c) && !draws(c));
    const dropped = [...table].filter(([, v]) => v === "").map(([k]) => k);
    expect(dropped.sort()).toEqual(blank.sort());
  });

  it("maps only characters the font draws", () => {
    const mapped = [...table].filter(([, v]) => v !== "").map(([k]) => k);
    expect(mapped.filter((c) => !draws(c)).join("")).toBe(blankButMapped);
  });
});

describe("AcadNusx quote keys", () => {
  const path = "fonts/acadnusx.ttf";
  it.skipIf(!existsSync(path))("have the same outlines as „ and “", () => {
    const bytes = readFileSync(path);
    const font = opentype.parse(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
    const outline = (c: string) => font.charToGlyph(c).path.toPathData(0);
    expect(outline("`")).toBe(outline("„"));
    expect(outline("~")).toBe(outline("“"));
  });
});
