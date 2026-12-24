import { describe, expect, it } from "vitest";
import { findDuplicateCells, literal, planEmptyCells, planFill, uniqueList, type FillOptions, type Matrix } from "../src";

const down: FillOptions = { action: "fill", direction: "down", nullFormulas: false };
const col = (...v: (string | number)[]): Matrix => v.map((x) => [x]);
const show = (w: { row: number; col: number; value?: unknown }[]) => w.map((x) => [x.row, x.col, x.value]);

describe("riempi celle vuote", () => {
  it("verso il basso e verso destra", () => {
    expect(show(planFill({ values: col("", "a", "", "", "b", "") }, down))).toEqual([[2, 0, "a"], [3, 0, "a"], [5, 0, "b"]]);
    expect(show(planFill({ values: [["a", "", "b"], ["", "c", ""]] }, { ...down, direction: "right" }))).toEqual([[0, 1, "a"], [1, 2, "c"]]);
  });

  it("salta le righe nascoste, anche come modello", () => {
    expect(show(planFill({ values: col("a", "b", "", ""), hidden: (r) => r === 1 || r === 2 }, down))).toEqual([[3, 0, "a"]]);
  });

  it("formule con risultato vuoto", () => {
    const g = { values: col("a", "", ""), formulas: col("a", '=""', "") };
    expect(planFill(g, down)).toEqual([]);
    expect(show(planFill(g, { ...down, nullFormulas: true }))).toEqual([[1, 0, "a"], [2, 0, "a"]]);
  });

  it("i testi restano testi e le date restano date", () => {
    expect(show(planFill({ values: col("007", "") }, down))).toEqual([[1, 0, "'007"]]);
    expect(planFill({ values: col(45000, ""), numberFormats: col("dd/mm/yyyy", "General") }, down)).toEqual([{ row: 1, col: 0, value: 45000, numberFormat: "dd/mm/yyyy" }]);
  });

  it("annulla il riempimento", () => {
    const undo: FillOptions = { ...down, action: "unfill" };
    expect(show(planFill({ values: col("a", "a", "", "a", "b", "a", 1, "1") }, undo))).toEqual([[1, 0, ""], [3, 0, ""]]);
    expect(planFill({ values: col("#N/A", "#N/A"), errors: [[true], [true]] }, undo)).toEqual([]);
  });
});

describe("literal", () => {
  it("protegge solo i testi che Excel convertirebbe", () => {
    for (const s of ["007", "1/2", "=A1", "-x", "mar 24", "gen-2026", "VERO", "10%", "'a"]) expect(literal(s)).toBe(`'${s}`);
    for (const s of ["Roma", "Via Roma 5", "A1", "", "marzo"]) expect(literal(s)).toBe(s);
    expect(literal(5)).toBe(5);
  });
});

describe("svuota celle", () => {
  const values: Matrix = [["", " ", "\n", "", "x "], ["\u00a0", " \t", 0, "", ""]];
  const formulas: Matrix = [["", " ", "\n", '=""', "x "], ["\u00a0", " \t", 0, "", ""]];
  const none = { ghost: false, spaces: false, nonPrintable: false, nullFormulas: false };
  const run = (o: Partial<typeof none>) => {
    const p = planEmptyCells({ values, formulas }, { ...none, ...o }, (r, c) => r === 0 && c === 0);
    return [p.writes.map((w) => `${w.row}${w.col}`).join(" "), p.count];
  };
  it("rispetta le opzioni", () => {
    expect(run({})).toEqual(["", 0]);
    expect(run({ spaces: true })).toEqual(["01", 1]);
    expect(run({ nonPrintable: true })).toEqual(["02 10", 2]);
    expect(run({ spaces: true, nonPrintable: true })).toEqual(["01 02 10 11", 4]);
    expect(run({ nullFormulas: true })).toEqual(["03", 1]);
    expect(run({ ghost: true })).toEqual(["00 13 14", 1]);
  });
});

describe("celle duplicate", () => {
  const values: Matrix = [["a", "b", "a"], ["A", "", ""], [1, "1", "a"]];
  it("raggruppa per valore, tipo e maiuscole", () => {
    const r = findDuplicateCells(values, { ignoreEmpty: true });
    expect(r.groups).toEqual([{ first: 0, dupes: [2, 8], qualified: true }]);
    expect(r.report).toEqual({ totalRows: 9, rowsWithDupes: 1, totalDupeRows: 2, uniqueRows: 7, maxDupes: 2 });
  });
  it("celle vuote e soglia", () => {
    const r = findDuplicateCells(values, { ignoreEmpty: false, minDupes: 2 });
    expect(r.groups.map((g) => [g.first, g.qualified])).toEqual([[0, true], [4, false]]);
  });
  it("salta gli errori", () => {
    expect(findDuplicateCells([["#N/A", "#N/A"]], { ignoreEmpty: true }, [[true, true]]).groups).toEqual([]);
  });
});

describe("elenco univoco", () => {
  const o = { ignoreCase: true, types: "all", sort: "none" } as const;
  const list = (values: Matrix, x: object) => uniqueList({ values }, { ...o, ...x }).map((i) => i.value);
  it("maiuscole, tipi e ordine", () => {
    const v: Matrix = [["b", "B", 10], ["", "à", 2], ["1", 1, "z"]];
    expect(list(v, {})).toEqual(["b", 10, "à", 2, "1", "z"]);
    expect(list(v, { ignoreCase: false })).toContain("B");
    expect(list(v, { types: "numbers" })).toEqual([10, 2, 1]);
    expect(list(v, { types: "text" })).toEqual(["b", "à", "1", "z"]);
    expect(list(v, { sort: "asc" })).toEqual(["1", 2, 10, "à", "b", "z"]);
    expect(list(v, { sort: "desc" })).toEqual(["z", "b", "à", 10, 2, "1"]);
  });
  it("salta celle nascoste ed errori, tiene il formato delle date", () => {
    const g = { values: [["x", 45000], ["#N/A", 45000.5]] as Matrix, errors: [[false, false], [true, false]], numberFormats: [["General", "dd/mm/yyyy"], ["General", "dd/mm/yyyy"]], hidden: (r: number, c: number) => r === 0 && c === 0 };
    expect(uniqueList(g, { ...o, sort: "asc" })).toEqual([
      { value: 45000, numberFormat: "dd/mm/yyyy" },
      { value: 45000.5, numberFormat: "dd/mm/yyyy" },
    ]);
  });
});
