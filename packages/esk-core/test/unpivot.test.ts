import { describe, expect, it } from "vitest";
import { buildUnpivotPreview, guessUnpivotShape, unpivot, type Grid, type UnpivotOptions } from "../src";

const o: UnpivotOptions = { fixedCols: 1, headerRows: 1, excludeEmpty: true, fillHeaders: true, order: "rows", variableNames: ["Mese"], valueName: "Valore" };
const simple: Grid = { values: [["Prodotto", "Gen", "Feb"], ["Viti", 10, ""], ["Dadi", 5, 7]] };
const values = (g: Grid, opts: UnpivotOptions) => unpivot(g, opts).rows.map((r) => r.map((c) => c.value));

describe("unpivot", () => {
  it("una riga per ogni dato, escludendo i vuoti", () => {
    const r = unpivot(simple, o);
    expect(r.header).toEqual(["Prodotto", "Mese", "Valore"]);
    expect(values(simple, o)).toEqual([["Viti", "Gen", 10], ["Dadi", "Gen", 5], ["Dadi", "Feb", 7]]);
    expect(r.excluded).toBe(1);
  });
  it("tiene i vuoti e segue l'ordine delle colonne, come ESK desktop", () => {
    expect(values(simple, { ...o, excludeEmpty: false, order: "columns" })).toEqual([["Viti", "Gen", 10], ["Dadi", "Gen", 5], ["Viti", "Feb", ""], ["Dadi", "Feb", 7]]);
  });
  it("ordina per colonne fisse e intestazioni", () => {
    expect(values(simple, { ...o, order: "sorted" })).toEqual([["Dadi", "Feb", 7], ["Dadi", "Gen", 5], ["Viti", "Gen", 10]]);
  });
  it("intestazioni su più righe con celle unite", () => {
    const g: Grid = { values: [["", 2025, "", 2026], ["Prodotto", "Gen", "Feb", "Gen"], ["Viti", 1, 2, 3]] };
    expect(values(g, { ...o, headerRows: 2 })).toEqual([["Viti", 2025, "Gen", 1], ["Viti", 2025, "Feb", 2], ["Viti", 2026, "Gen", 3]]);
    expect(values(g, { ...o, headerRows: 2, fillHeaders: false })[1]).toEqual(["Viti", "", "Feb", 2]);
    expect(unpivot(g, { ...o, headerRows: 2, variableNames: ["Anno", "Mese"] }).header).toEqual(["Prodotto", "Anno", "Mese", "Valore"]);
  });
  it("con tre livelli un gruppo nuovo non eredita dal precedente", () => {
    const g: Grid = { values: [["", "A", "", "B"], ["", "x", "", ""], ["P", 1, 2, 3], ["v", 10, 20, 30]] };
    expect(values(g, { ...o, headerRows: 3 })).toEqual([["v", "A", "x", 1, 10], ["v", "A", "x", 2, 20], ["v", "B", "", 3, 30]]);
  });
  it("conserva formati ed errori", () => {
    const g: Grid = { values: [["P", 46023], ["a", "#N/A"]], numberFormats: [["General", "mmm-yy"], ["General", "General"]], text: [["P", "gen-26"], ["a", "#N/D"]], errors: [[false, false], [false, true]] };
    expect(unpivot(g, o).rows[0].slice(1)).toEqual([{ value: 46023, text: "gen-26", numberFormat: "mmm-yy" }, { value: "#N/A", text: "#N/D", error: true }]);
  });
  it("salta righe e colonne nascoste", () => {
    expect(values({ ...simple, hidden: (r, c) => r === 1 || c === 1 }, o)).toEqual([["Dadi", "Feb", 7]]);
  });
  it("senza colonne fisse", () => {
    expect(values({ values: [["A", "B"], [1, 2]] }, { ...o, fixedCols: 0 })).toEqual([["A", 1], ["B", 2]]);
  });
  it("anteprima", () => {
    const p = buildUnpivotPreview(unpivot(simple, o), 1);
    expect(p.columns.map((c) => c.label)).toEqual(["Prodotto", "Mese", "Valore"]);
    expect(p.rows).toHaveLength(3);
  });
});

describe("struttura proposta", () => {
  it("dalle celle vuote nell'angolo", () => {
    expect(guessUnpivotShape({ values: [["", "", 2025, ""], ["Reg", "Prod", "Gen", "Feb"], ["N", "Viti", 1, 2]] })).toEqual({ fixedCols: 2, headerRows: 2 });
  });
  it("dalle colonne che non sono numeriche", () => {
    expect(guessUnpivotShape({ values: [["Reg", "Prod", "Gen", "Feb"], ["N", "Viti", 1, 2]] })).toEqual({ fixedCols: 2, headerRows: 1 });
    expect(guessUnpivotShape({ values: [["A", "B"], ["x", "y"]] })).toEqual({ fixedCols: 1, headerRows: 1 });
    expect(guessUnpivotShape({ values: [["A"], [1]] })).toEqual({ fixedCols: 0, headerRows: 1 });
  });
});
