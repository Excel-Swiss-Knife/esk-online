import { describe, expect, it } from "vitest";
import { cleanFileName, cleanSheetName, planSheetNames, quoteSheetName, splitAddress, uniqueNames } from "../src";

describe("nomi dei fogli", () => {
  it("sostituisce i caratteri vietati e accorcia a 31", () => {
    expect(cleanSheetName("31/01/2026")).toBe("31_01_2026");
    expect(cleanSheetName("a[b]*?:\\")).toBe("a_b_____");
    expect(cleanSheetName("x".repeat(40))).toHaveLength(31);
    expect(cleanSheetName("'nord'")).toBe("_nord_");
    expect(cleanSheetName("Cronologia")).toBe("Cronologia_");
  });
  it("numera i nomi già presenti senza superare 31 caratteri", () => {
    expect(planSheetNames(["Roma", "roma"], ["ROMA"])).toEqual(["Roma_001", "roma_002"]);
    const [a, b] = planSheetNames(["x".repeat(40), "x".repeat(41)], []);
    expect(a).toHaveLength(31);
    expect(b).toBe("x".repeat(27) + "_001");
  });
});

describe("nomi dei file", () => {
  it("evita caratteri e nomi non ammessi da Windows o da Excel", () => {
    expect(cleanFileName('a/b:"c".')).toBe("a_b__c_");
    expect(cleanFileName("Sud: isole [2]")).toBe("Sud_ isole _2_");
    expect(cleanFileName("CON")).toBe("CON_");
    expect(cleanFileName(" . ")).toBe("_");
    expect(uniqueNames(["a", "A"])).toEqual(["a", "A_001"]);
  });
});

describe("indirizzi", () => {
  it("separa foglio e celle", () => {
    expect(splitAddress("A1:B2")).toEqual({ address: "A1:B2" });
    expect(splitAddress("Foglio2!A1")).toEqual({ sheet: "Foglio2", address: "A1" });
    expect(splitAddress(`${quoteSheetName("L'anno")}!C3`)).toEqual({ sheet: "L'anno", address: "C3" });
  });
});
