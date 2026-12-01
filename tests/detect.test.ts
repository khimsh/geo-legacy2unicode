import { describe, expect, it } from "vitest";
import { detect, loadModels } from "../src/core/detect.ts";

const models = await loadModels();
const run = (text: string) => detect(text, models).map((p) => p.text).join("");

describe("detect", () => {
  it("converts AcadNusx text", () => {
    expect(run("sarezidento programa `infeqciuri sneulebebi~")).toBe("სარეზიდენტო პროგრამა „ინფექციური სნეულებები“");
  });

  it("leaves English alone", () => {
    const en = "The International Sepsis Forum Consensus Conference on Definitions of Infection";
    expect(run(en)).toBe(en);
  });

  it("decides word by word in mixed text", () => {
    expect(run("Semdegi wigni: Harrison's Principles of Internal Medicine, 18th edition")).toBe(
      "შემდეგი წიგნი: Harrison's Principles of Internal Medicine, 18th edition",
    );
  });

  it("lets short words follow their neighbours", () => {
    expect(run("diagnostika da mkurnaloba")).toBe("დიაგნოსტიკა და მკურნალობა");
  });

  it("drops AutoCorrect's stray capitals but keeps capitals that mean something", () => {
    expect(run("Mmuxli 1. programis mizani")).toBe("მუხლი 1. პროგრამის მიზანი");
    expect(run("virusuli hepatitebi A, B da C")).toBe("ვირუსული ჰეპატიტები A, B და C");
  });

  it("converts list markers with their paragraph", () => {
    expect(run("T) pacientis gasinjva")).toBe("თ) პაციენტის გასინჯვა");
  });

  it("leaves web addresses and acronyms alone", () => {
    expect(run("ix. http://www.moh.gov.ge da HSV infeqcia")).toBe("იხ. http://www.moh.gov.ge და HSV ინფექცია");
  });

  it("leaves Unicode Georgian and Cyrillic alone", () => {
    expect(run("საქართველო Руководство")).toBe("საქართველო Руководство");
  });

  it("finds the Latin-1 encodings too", () => {
    expect(run("ÓÀØÀÒÈÅÄËÏ")).toBe("საქართველო"); // Geo_Times
  });

  it("offers a table for words it left, so the reader can convert them after all", () => {
    const coli = detect("infections caused by E. coli bacteria", models).find((p) => p.original === "coli")!;
    expect(coli.text).toBe("coli");
    expect(coli.candidate).toBe("acadnusx");
  });

  it("reports which table each converted piece used", () => {
    const pieces = detect("saqarTvelo", models);
    expect(pieces).toEqual([{ original: "saqarTvelo", text: "საქართველო", table: "acadnusx" }]);
  });
});
