import { describe, expect, it } from "vitest";
import { collapseInside, excelTrim, planTrim, trimText, vbaLTrim, vbaRTrim } from "../src";

describe("funzioni di base", () => {
  it("excelTrim si comporta come ANNULLA.SPAZI", () => {
    expect(excelTrim("  a   b  c  ")).toBe("a b c");
    expect(excelTrim("\ta  b\t")).toBe("\ta b\t"); // solo il carattere 32
    expect(excelTrim("a\u00a0\u00a0b")).toBe("a\u00a0\u00a0b"); // spazio unificatore intatto
  });
  it("LTrim e RTrim tolgono solo gli spazi ai lati", () => {
    expect(vbaLTrim("  a  b  ")).toBe("a  b  ");
    expect(vbaRTrim("  a  b  ")).toBe("  a  b");
  });
  it("comprime tutte le sequenze interne, anche di tab e a capo", () => {
    expect(collapseInside("  a  b  c  ")).toBe("  a b c  ");
    expect(collapseInside("a\t\tb")).toBe("a b");
    expect(collapseInside("a b")).toBe("a b");
  });
  it("combina le opzioni personalizzate", () => {
    expect(trimText("  a   b  ", { mode: "custom", leading: true })).toBe("a   b  ");
    expect(trimText("  a   b  ", { mode: "custom", leading: true, trailing: true, inside: true })).toBe("a b");
  });
});

describe("planTrim", () => {
  const values = [
    ["  ciao  ", 12, ""],
    ["ok", " x ", true],
  ];
  const formulas = [
    ["  ciao  ", 12, ""],
    ["ok", '=" x "', true],
  ];

  it("scrive solo le celle di testo che cambiano", () => {
    const w = planTrim(values, formulas, { mode: "all" });
    expect(w).toEqual([
      { row: 0, col: 0, value: "ciao" },
      { row: 1, col: 1, value: "x" },
    ]);
  });

  it("con Mantieni le formule racchiude la formula in TRIM", () => {
    const w = planTrim(values, formulas, { mode: "all", keepFormulas: true });
    expect(w[1]).toEqual({ row: 1, col: 1, formula: '=TRIM(" x ")' });
  });

  it("non racchiude di nuovo una formula già in TRIM", () => {
    const w = planTrim([["a  b"]], [['=TRIM(A1)&"  b"']], { mode: "all", keepFormulas: true });
    expect(w).toEqual([]);
  });

  it("i codici con zeri iniziali o più di 15 cifre restano testo", () => {
    const values = [[" 1234567890123456789 "], [" 007 "], [" 12 "], [" 0 "]];
    expect(planTrim(values, values, { mode: "all" }).map((w) => w.value)).toEqual(["'1234567890123456789", "'007", "12", "0"]);
  });
  it("senza opzioni non fa nulla", () => {
    expect(planTrim(values, formulas, { mode: "custom" })).toEqual([]);
  });
});
