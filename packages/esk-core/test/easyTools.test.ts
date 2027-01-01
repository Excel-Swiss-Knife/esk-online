import { describe, expect, it } from "vitest";
import { ifErrorTransform, isCallOf, percentTransform, planCells, planNewSheets, randomFill, randomFillChoices, replaceResultTransform, sortSheetNames, type CellTransform, type RandomFillOptions } from "../src";

const run = (t: CellTransform, value: string | number, formula?: string, numberFormat = "General", error = false) => {
  const [w] = planCells({ values: [[value]], formulas: [[formula ?? value]], numberFormats: [[numberFormat]], errors: [[error]] }, t, true);
  return w && (w.formula ?? w.value);
};

describe("numeri casuali", () => {
  const o: RandomFillOptions = { min: 1, max: 6, decimals: 0, unique: "none" };
  it("restano tra gli estremi, compresi, con i decimali richiesti", () => {
    const all = randomFill(300, 2, o).flat();
    expect(new Set(all)).toEqual(new Set([1, 2, 3, 4, 5, 6]));
    expect(randomFill(1, 2, { ...o, min: 0.1, max: 0.3, decimals: 1 }, () => 0.999)).toEqual([[0.3, 0.3]]);
    expect(randomFill(1, 1, { ...o, min: -2.5, max: -1.5 }, () => 0)).toEqual([[-2]]);
  });
  it("senza duplicati nell'intervallo o sulla riga", () => {
    expect(randomFill(2, 3, { ...o, unique: "all" }).flat().sort()).toEqual([1, 2, 3, 4, 5, 6]);
    for (const row of randomFill(20, 6, { ...o, unique: "row" })) expect(new Set(row).size).toBe(6);
  });
  it("quanti numeri diversi ci sono", () => {
    expect(randomFillChoices({ ...o, min: 0, max: 0.3, decimals: 1 })).toBe(4);
    expect(randomFillChoices({ ...o, min: 5, max: 1 })).toBe(0);
    expect(randomFillChoices({ ...o, min: 1.2, max: 1.8 })).toBe(0);
  });
});

describe("strumenti sulle formule", () => {
  it("riconosce una chiamata che comprende tutta la formula", () => {
    expect(isCallOf("IFERROR", '=IFERROR(A1&")",0)')).toBe(true);
    expect(isCallOf("IFERROR", "=IFERROR(A1,0)+B1")).toBe(false);
  });
  it("SE.ERRORE", () => {
    const t = ifErrorTransform({ value: "" });
    expect(run(t, "#DIV/0!", "=1/0", "General", true)).toBe('=IFERROR(1/0,"")');
    expect(run(t, 1, '=IFERROR(A1,"")')).toBeUndefined();
    expect(run(t, 1, "=IFERROR(A1,0)+B1")).toBe('=IFERROR(IFERROR(A1,0)+B1,"")');
    expect(run(t, 5)).toBeUndefined();
    expect(run(ifErrorTransform({ value: "0,5" }), 1, "=A1")).toBe("=IFERROR(A1,0.5)");
    expect(run(ifErrorTransform({ value: 'n"d' }), 1, "=A1")).toBe('=IFERROR(A1,"n""d")');
  });
  it("sostituisce il risultato, una volta sola", () => {
    const t = replaceResultTransform({ result: "0", value: "" });
    expect(run(t, 0, "=A1+B1")).toBe('=IF(A1+B1=0,"",A1+B1)');
    expect(run(t, 0, '=IF(A1+B1=0,"",A1+B1)')).toBeUndefined();
    expect(run(t, 0, "=A1=B1")).toBe('=IF((A1=B1)=0,"",A1=B1)');
    expect(run(t, 0, '=IF((A1=B1)=0,"",A1=B1)')).toBeUndefined();
    expect(run(replaceResultTransform({ result: "vero", value: "Sì" }), 1, "=A1")).toBe('=IF(A1=TRUE,"Sì",A1)');
  });
  it("percentuali", () => {
    const t = percentTransform({ keepFormulas: true });
    expect(run(t, 0.07, undefined, "0%")).toBe(7);
    expect(run(t, 0.07, undefined, '0"%"')).toBeUndefined();
    expect(run(t, 0.5, "=A1/B1", "0.00%")).toBe("=(A1/B1)*100");
    expect(run(percentTransform({ keepFormulas: false }), 0.5, "=A1/B1", "0.00%")).toBe(50);
    expect(run(t, "x", undefined, "0%")).toBeUndefined();
  });
});

describe("fogli", () => {
  it("ordine alfabetico con i numeri", () => {
    expect(sortSheetNames(["Foglio10", "foglio2", "Éa", "Eb"], false)).toEqual(["Éa", "Eb", "foglio2", "Foglio10"]);
    expect(sortSheetNames(["a", "B", "c"], true)).toEqual(["c", "B", "a"]);
  });
  it("nuovi fogli: distinti, validi, senza quelli esistenti", () => {
    expect(planNewSheets(["Roma", "roma", " ", "1/2", "Dati", "DATI"], ["dati"])).toEqual({ create: ["Roma", "1_2"], existing: ["Dati"] });
  });
});
