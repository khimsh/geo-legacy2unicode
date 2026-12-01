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

  it("uses the AcadNusx table for Grigolia and LitNusx, which share its layout", () => {
    expect(tableFor("Grigolia")).toBe(acad);
    expect(tableFor("LitNusx")).toBe(acad);
  });
});

describe("AcadNusx", () => {
  it("maps all 33 letters", () => {
    expect([...acad.values()].filter((v) => /\p{Script=Georgian}/u.test(v))).toHaveLength(33);
    expect(convert("saqarTvelo", acad)).toBe("საქართველო");
  });

  it("turns AcadMtavr into ordinary Mkhedruli, not Mtavruli", () => {
    expect(convert("programis specifiuri nawili", tableFor("AcadMtavr")!)).toBe("პროგრამის სპეციფიური ნაწილი");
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

  it("maps the punctuation keys to what the font draws", () => {
    expect(convert("`infeqciuri sneulebebi~", acad)).toBe("„ინფექციური სნეულებები“");
    expect(convert("infeqciebi _ sapronozebi", acad)).toBe("ინფექციები – საპრონოზები");
    expect(convert("moduli #3, $ 2", acad)).toBe("მოდული №3, § 2");
  });

  it("drops characters the font draws nothing for", () => {
    expect(convert("Mmuxli 1. Ggulmkerdis", acad)).toBe("მუხლი 1. გულმკერდის");
    expect(convert("Profesiuli", acad)).toBe("როფესიული"); // as the original showed it
  });
});
