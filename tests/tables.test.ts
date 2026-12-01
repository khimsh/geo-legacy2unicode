import { describe, expect, it } from "vitest";
import { TABLES, convert, tableFor } from "../src/core/tables.ts";

const acad = TABLES["acadnusx"]!;

describe("tableFor", () => {
  it("knows the legacy fonts by name", () => {
    expect(tableFor("AcadNusx")).toBe(acad);
    expect(tableFor("AcadMtavr")).toBe(acad);
    expect(tableFor("ZzzKolkheti")).toBe(TABLES["kolkheti"]);
  });

  it("leaves Unicode fonts alone", () => {
    for (const f of ["Sylfaen", "Times New Roman", "Calibri", "Arial"]) expect(tableFor(f)).toBeUndefined();
  });

  // Found in samples/ on 2026-12-01: same keyboard layout, not matched yet.
  it.todo("recognises Grigolia and LitNusx");
});

describe("AcadNusx", () => {
  it("maps all 33 letters", () => {
    expect(acad.size).toBe(33);
    expect(convert("saqarTvelo", acad)).toBe("საქართველო");
  });

  it("converts passages from samples/ as a reader of the original sees them", () => {
    expect(convert("sareanimacio RonisZiebebis Catareba", acad)).toBe("სარეანიმაციო ღონისძიებების ჩატარება");
    expect(convert("v.xavTasi, n. kaxeTeliZe", acad)).toBe("ვ.ხავთასი, ნ. კახეთელიძე");
    expect(convert("WuWyiani", acad)).toBe("ჭუჭყიანი");
  });

  it("leaves Roman numerals, digits and Unicode Georgian as they are", () => {
    expect(convert("Tavi IV. 2010 w.", acad)).toBe("თავი IV. 2010 წ.");
    expect(convert("moduli 3. ნაწლავის", acad)).toBe("მოდული 3. ნაწლავის");
  });

  // Seen in samples/, not decided yet; see the 2026-12-01 report.
  it.todo("` and ~ become the Georgian quotes „ and “");
  it.todo("_ becomes a dash");
  it.todo("# becomes №");
  it.todo("stray capitals such as the M in 'Mmuxli' are dropped, if the font draws nothing for them");
});
