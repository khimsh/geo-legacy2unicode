/**
 * The AcadNusx table checked against the font itself: every key the table
 * maps must draw a glyph, every key it drops must draw nothing, and every
 * other key the font has must draw something (so it is right to keep it).
 * Skips when fonts/acadnusx.ttf is missing.
 */

import { existsSync, readFileSync } from "node:fs";
import opentype from "opentype.js";
import { describe, expect, it } from "vitest";
import { TABLES } from "../src/core/tables.ts";

const FONT = "fonts/acadnusx.ttf";

describe.skipIf(!existsSync(FONT))("AcadNusx table against the font", () => {
  const bytes = readFileSync(FONT);
  const font = opentype.parse(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
  const draws = (c: string) => font.charToGlyph(c).path.commands.length > 0;
  const acad = TABLES["acadnusx"]!;
  const printable = Array.from({ length: 0x7f - 0x21 }, (_, i) => String.fromCharCode(0x21 + i));

  it("drops exactly the printable keys the font draws nothing for", () => {
    const empty = [...printable, "…"].filter((c) => font.hasChar(c) && !draws(c));
    const dropped = [...acad].filter(([, v]) => v === "").map(([k]) => k);
    expect(dropped.sort()).toEqual(empty.sort());
  });

  it("maps only keys the font draws", () => {
    const mapped = [...acad].filter(([, v]) => v !== "").map(([k]) => k);
    expect(mapped.filter((c) => !draws(c))).toEqual([]);
  });

  it("maps keys whose glyph is the same as the Unicode character's", () => {
    const outline = (c: string) => font.charToGlyph(c).path.toPathData(0);
    expect(outline("`")).toBe(outline("„"));
    expect(outline("~")).toBe(outline("“"));
  });
});
