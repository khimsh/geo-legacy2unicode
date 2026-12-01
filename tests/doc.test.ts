/**
 * The .doc reader, tested on the real documents in samples/ (not in git;
 * these tests skip when the folder is missing). The expected numbers were
 * checked against an independent Python reader on 2026-12-01.
 */

import { existsSync, readFileSync } from "node:fs";
import { beforeAll, describe, expect, it } from "vitest";
import { readDoc } from "../src/doc/read.ts";
import { readDocument } from "../src/read.ts";

const ORTHODONTICS = "samples/20250320030018-ორთოდონტია.doc";

const charsByFont = (doc: ReturnType<typeof readDoc>) => {
  const m: Record<string, number> = {};
  for (const s of doc.segments) m[s.font] = (m[s.font] ?? 0) + s.text.replace(/\s/g, "").length;
  return m;
};

describe.skipIf(!existsSync(ORTHODONTICS))("readDoc on samples/", () => {
  // Read in beforeAll: a skipped describe's body still runs while tests are collected.
  let doc: ReturnType<typeof readDoc>;
  beforeAll(() => {
    doc = readDoc(new Uint8Array(readFileSync(ORTHODONTICS)));
  });

  it("finds the fonts of each run", () => {
    expect(charsByFont(doc)).toMatchObject({ AcadNusx: 19853, "Times New Roman": 1993, Sylfaen: 76 });
  });

  it("reads the text in order, split at paragraphs", () => {
    expect(doc.segments.slice(0, 2).map((s) => s.text.trim())).toEqual(["danarTi 18", "sarezidento programa"]);
    expect(doc.segments[0]).toMatchObject({ story: "main", font: "AcadNusx" });
  });

  it("is chosen by content, not by file name", () => {
    expect(readDocument(new Uint8Array(readFileSync(ORTHODONTICS))).format).toBe("doc");
  });
});

describe("readDoc on other input", () => {
  it("rejects files that are not OLE compound files", () => {
    expect(() => readDoc(new Uint8Array(1024))).toThrow("not an OLE compound file");
  });
});
