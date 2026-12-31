import { describe, expect, it } from "vitest";
import {
  buildCopyPreview,
  buildDeletionPreview,
  buildDuplicateCellsPreview,
  buildEmptyCellsPreview,
  buildFillPreview,
  buildInsertPreview,
  buildJoinPreview,
  buildListPreview,
  buildRandomFillPreview,
  buildRearrangePreview,
  buildUniqueListPreview,
  mirrorOrder,
  planInsertions,
  planJoin,
  planLineDeletions,
  planSheetOrder,
  randomFill,
  seededRandom,
  shuffleOrder,
  sliceGrid,
  subtotalLines,
  transposeGrid,
  uniqueList,
  type Grid,
  type InsertOptions,
  type PreviewTable,
} from "../src";

const at = { row: 0, col: 0 };
const texts = (t: PreviewTable) => t.rows.map((r) => r.cells.map((c) => c.parts.map((p) => p.text).join("")));
const states = (t: PreviewTable) => t.rows.map((r) => r.cells.map((c) => c.state));
const labels = (t: PreviewTable) => t.rows.map((r) => r.label);
const heads = (t: PreviewTable) => t.columns.map((c) => c.label);

describe("numeri casuali con seme", () => {
  it("lo stesso seme dà la stessa sequenza, un altro no", () => {
    expect(shuffleOrder(5, 5, seededRandom(7))).toEqual(shuffleOrder(5, 5, seededRandom(7)));
    expect(shuffleOrder(5, 5, seededRandom(7))).not.toEqual(shuffleOrder(5, 5, seededRandom(8)));
  });
  it("le prime righe non dipendono da quante se ne generano", () => {
    for (const unique of ["none", "all", "row"] as const) {
      const o = { min: 1, max: 5000, decimals: 0, unique };
      expect(randomFill(200, 4, o, seededRandom(3)).slice(0, 50)).toEqual(randomFill(50, 4, o, seededRandom(3)));
    }
  });
  it("segna le celle sovrascritte e lascia stare quelle nascoste", () => {
    const grid: Grid = { values: [["x", ""], ["y", ""]], hidden: (r) => r === 1 };
    const { table, overwritten } = buildRandomFillPreview(grid, [[1, 2], [3, 4]], 1, 100, at);
    expect(texts(table)).toEqual([["1", "2"], ["y", ""]]);
    expect(states(table)).toEqual([["overwritten", "new"], [undefined, undefined]]);
    expect([overwritten, table.more]).toEqual([1, 98]);
  });
});

describe("sliceGrid", () => {
  it("rinumera anche le celle nascoste", () => {
    const g = sliceGrid({ values: [[1, 2], [3, 4], [5, 6]], hidden: (r) => r === 2 }, { row: 1, col: 1, rows: 2, cols: 1 });
    expect(g.values).toEqual([[4], [6]]);
    expect([g.hidden!(0, 0), g.hidden!(1, 0)]).toEqual([false, true]);
  });
});

describe("riempi e svuota", () => {
  it("il valore scende lungo tutta la serie di celle vuote", () => {
    const { table, changed } = buildFillPreview({ values: [["a"], [""], [""], ["b"]] }, { action: "fill", direction: "down", nullFormulas: false }, { row: 4, col: 2 });
    expect(texts(table)).toEqual([["a"], ["a"], ["a"]]);
    expect([labels(table), heads(table), changed]).toEqual([["5", "6", "7"], ["C"], 2]);
  });
  it("non elenca le celle già vuote e mostra quelle fantasma", () => {
    const grid: Grid = { values: [["", "", " "]], filled: [[false, true, true]] };
    const { table } = buildEmptyCellsPreview(grid, { ghost: true, spaces: true, nonPrintable: true, nullFormulas: false }, at, "(testo vuoto)");
    expect(labels(table)).toEqual(["B1", "C1"]);
    expect(texts(table)).toEqual([["(testo vuoto)", ""], [" ", ""]]);
  });
});

describe("celle duplicate ed elenchi", () => {
  const grid: Grid = { values: [["a", "b"], ["a", "c"]] };
  const o = { ignoreEmpty: true, minDupes: 0, keepFirst: true, differentColors: false, color: "#FFFF00" };
  const l = { value: "Valore", count: "N", empty: "(vuoto)" };
  it("colora, svuota o conta", () => {
    expect(buildDuplicateCellsPreview(grid, { ...o, action: "highlight" }, at, l).affected).toBe(2);
    expect(states(buildDuplicateCellsPreview(grid, { ...o, action: "clear" }, at, l).table)[0]).toContain("gone");
    expect(texts(buildDuplicateCellsPreview(grid, { ...o, action: "nothing" }, at, l).table)).toEqual([["a", "1"]]);
  });
  it("l'elenco univoco si vede come nel foglio", () => {
    const g: Grid = { values: [[46000], [2]], text: [["09/12/2025"], ["2"]], numberFormats: [["dd/mm/yyyy"], ["General"]] };
    const items = uniqueList(g, { ignoreCase: true, types: "all", sort: "none" });
    expect(texts(buildUniqueListPreview(g, items, "Elenco"))).toEqual([["09/12/2025"], ["2"]]);
  });
  it("gli elenchi lunghi si fermano a 50 righe", () => {
    const t = buildListPreview(["x"], Array.from({ length: 70 }, (_, i) => [String(i)]));
    expect([t.rows.length, t.more]).toEqual([50, 20]);
  });
});

describe("concatena", () => {
  const grid: Grid = { values: [["a", "b"], ["c", "d"]] };
  it("mostra il risultato e le colonne che spariscono", () => {
    const o = { axis: "columns" as const, delimiter: "-", ignoreEmpty: true, originals: "delete" as const, inPlace: true };
    const t = buildJoinPreview(grid, planJoin(grid, o), o, at, "Risultato");
    expect(texts(t)).toEqual([["a-b", "a", "b"], ["c-d", "c", "d"]]);
    expect(t.columns.map((c) => !!c.removed)).toEqual([false, false, true]);
    expect(states(t)[0]).toEqual(["new", "gone", "gone"]);
  });
  it("per le righe scambia gli assi", () => {
    const o = { axis: "rows" as const, delimiter: "", ignoreEmpty: true, originals: "nothing" as const, inPlace: false };
    const t = buildJoinPreview(grid, planJoin(grid, o), o, at, "Risultato");
    expect([labels(t), heads(t), texts(t)[0]]).toEqual([["A", "B"], ["Risultato", "1", "2"], ["ac", "a", "c"]]);
  });
});

describe("elimina righe e colonne", () => {
  const none = { emptyRows: false, emptyCols: false, nullFormulas: false, hiddenRows: false, hiddenCols: false, firstRows: 0, firstCols: 0 };
  const grid: Grid = { values: [["a", "", "x"], ["", "", ""], ["b", "", ""], ["", "", ""]], formulas: [["a", "", "x"], ["", "", ""], ["b", "", ""], ["", '=""', ""]] };
  const all = { row: 0, col: 0, rows: 4, cols: 3 };
  it("le formule vuote contano solo se richiesto", () => {
    expect(planLineDeletions(grid, all, { ...none, emptyRows: true, emptyCols: true })).toEqual({ rows: [1], cols: [] });
    expect(planLineDeletions(grid, all, { ...none, emptyRows: true, emptyCols: true, nullFormulas: true })).toEqual({ rows: [1, 3], cols: [1] });
  });
  it("resta nell'intervallo scelto e poi conta le prime righe", () => {
    expect(planLineDeletions(grid, { ...all, row: 2, rows: 2 }, { ...none, emptyRows: true, nullFormulas: true, firstRows: 1 })).toEqual({ rows: [0, 3], cols: [] });
  });
  it("tutto nascosto: non si può dire", () => {
    expect(planLineDeletions({ ...grid, hidden: () => true }, all, { ...none, hiddenRows: true })).toBeUndefined();
  });
  it("mostra le righe vicine e segna quelle da togliere", () => {
    const t = buildDeletionPreview({ values: Array.from({ length: 10 }, (_, i) => [i]) }, [5], [], at);
    expect(labels(t)).toEqual(["5", "6", "7"]);
    expect(t.rows.map((r) => !!r.removed)).toEqual([false, true, false]);
  });
});

describe("inserisci righe e colonne", () => {
  const grid: Grid = { values: [["Reg", "Imp"], ["N", 1], ["N", 2], ["S", 5]] };
  const o: InsertOptions = { header: 1, where: "change", step: 1, key: 0, count: 1, minusOne: false, extra: "subtotal" };
  it("i subtotali compaiono nelle righe nuove", () => {
    const t = buildInsertPreview(grid, planInsertions(grid.values, o), subtotalLines(grid, o), o, "rows", at, () => "Tot");
    expect(texts(t)).toEqual([["Reg", "Imp"], ["N", "1"], ["N", "2"], ["Tot", "3"], ["S", "5"], ["Tot", "5"]]);
    expect(states(t)[3]).toEqual(["new", "new"]);
  });
  it("con celle nascoste la somma non si anticipa", () => {
    const t = buildInsertPreview({ ...grid, hidden: (r) => r === 1 }, planInsertions(grid.values, o), [1], o, "rows", at, () => "Tot");
    expect(texts(t)[3]).toEqual(["Tot", "Σ"]);
  });
  it("per le colonne si passa la griglia trasposta", () => {
    const g = transposeGrid(grid);
    const every: InsertOptions = { ...o, where: "every", header: 0, extra: "none" };
    const t = buildInsertPreview(g, planInsertions(g.values, every), [], every, "columns", at, () => "");
    expect([heads(t), t.columns.map((c) => c.kind), texts(t)[1]]).toEqual([["A", "B", "C"], [undefined, "new", undefined], ["N", "", "1"]]);
  });
});

describe("sposta e copia", () => {
  it("specchia: l'intestazione dice da dove arriva la colonna", () => {
    const t = buildRearrangePreview({ values: [["a", "b", "c"]] }, mirrorOrder(1, 3, "columns"), at, "columns");
    expect([heads(t), texts(t)]).toEqual([["A ← C", "B", "C ← A"], [["c", "b", "a"]]]);
  });
  it("copia: usa le righe della destinazione e segna quelle occupate", () => {
    const { table, occupied } = buildCopyPreview({ values: [["a"], ["b"], ["c"]] }, [0, 2], [0], at, { rows: [4, 7], cols: [1], occupied: (r) => r === 7 });
    expect([labels(table), heads(table), texts(table), occupied]).toEqual([["5", "8"], ["B"], [["a"], ["c"]], 1]);
    expect(states(table)).toEqual([[undefined], ["overwritten"]]);
  });
});

describe("planSheetOrder", () => {
  const names = ["F10", "VH", "f2", "Alfa"];
  it("gli spostamenti, eseguiti uno alla volta, danno l'ordine promesso", () => {
    const order = planSheetOrder(names, new Set(["VH"]), "F10", "Alfa", false)!;
    const now = [...names];
    for (const { name, at: to } of order.moves) now.splice(to, 0, ...now.splice(now.indexOf(name), 1));
    expect(now).toEqual(order.names);
    expect(order.names.filter((n) => n !== "VH")).toEqual(["Alfa", "f2", "F10"]);
  });
  it("un foglio che non c'è più", () => {
    expect(planSheetOrder(names, new Set(), "x", "Alfa", false)).toBeUndefined();
  });
});
