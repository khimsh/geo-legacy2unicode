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

  it("uses the AcadNusx table for the fonts that share its layout", () => {
    for (const f of ["Grigolia", "LitNusx", "LitMtavrPS"]) expect(tableFor(f)).toBe(acad);
  });

  it("leaves Academiuri Nu and academiury alone until their layouts are known", () => {
    expect(tableFor("Academiuri Nu")).toBeUndefined();
    expect(tableFor("academiury")).toBeUndefined();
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

describe("Geo fonts (Geo_Times, Geo_Academiuri, SPAcademi)", () => {
  const geo = TABLES["geo-latin1"]!;

  it("convert the Latin-1 letters and nothing else", () => {
    expect(tableFor("Geo_Times")).toBe(geo);
    expect(convert("ÓÀØÀÒÈÅÄËÏ", geo)).toBe("საქართველო");
    expect(convert("Harrison's Principles, 18th ed.", geo)).toBe("Harrison's Principles, 18th ed.");
  });
});

describe("AAAcademiury", () => {
  const t = TABLES["aaacademiury"]!;
  it("converts Latin-1 in Russian-alphabet order, either case, and leaves ASCII", () => {
    expect(tableFor("AAAcademiury")).toBe(t);
    expect(convert("ÑÀÜÀÐÛÂÅËÎ", t)).toBe("საქართველო");
    expect(convert("ñàüàðûâåëî (ICD-10)", t)).toBe("საქართველო (ICD-10)");
    expect(convert("¿Å¡", t)).toBe("ჰეჰ");
  });
});

describe("G&G_LiterM", () => {
  const t = TABLES["gg-literm"]!;
  it("puts ჩ on G and maps its own punctuation", () => {
    expect(tableFor("G&G_LiterM")).toBe(t);
    expect(convert("Gveni `saqarTvelo~", t)).toBe("ჩვენი „საქართველო“");
    expect(convert("Cveni", t)).toBe("Cვენი"); // no C in the font: Word shows a fallback Latin C
  });
  it("is not used for G&G_Liter, which is unchecked", () => {
    expect(tableFor("G&G_Liter")).toBeUndefined();
  });
});
