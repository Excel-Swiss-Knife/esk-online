import { describe, expect, it } from "vitest";
import { markFilled, partiallyEmptyRows, planDeletions, planInsertions, rectAfterDeletion, subtotalLines, transpose, type InsertOptions } from "../src";

const base: InsertOptions = { header: 1, where: "every", step: 2, key: 0, count: 1, minusOne: false, extra: "none" };
const rows = (...v: (string | number)[]) => v.map((x) => [x]);

describe("eliminazione di righe e colonne", () => {
  it("dice dove finisce un intervallo dopo le eliminazioni", () => {
    const rect = { row: 5, col: 2, rows: 10, cols: 4 };
    // Righe 1 e 3 sopra, 5 e 14 dentro (prima e ultima), 15 appena sotto; colonna 0 a sinistra, 6 a destra
    expect(rectAfterDeletion(rect, { rows: [1, 3, 5, 14, 15], cols: [0, 6] })).toEqual({ row: 3, col: 1, rows: 8, cols: 4 });
    expect(rectAfterDeletion(rect, { rows: [], cols: [] })).toEqual(rect);
    expect(rectAfterDeletion(rect, { rows: [], cols: [2, 3, 4, 5] })).toMatchObject({ cols: 0 });
  });

  it("trova righe e colonne piene, con e senza formule vuote", () => {
    const part = { values: [["a", "", ""], ["", "", ""], ["", "", ""]], formulas: [["a", "", ""], ["", '=""', ""], ["", "", ""]] };
    const [r1, c1, r2, c2] = [new Set<number>(), new Set<number>(), new Set<number>(), new Set<number>()];
    markFilled(part, 10, false, r1, c1);
    markFilled(part, 10, true, r2, c2);
    expect([[...r1], [...c1]]).toEqual([[10, 11], [0, 1]]);
    expect([[...r2], [...c2]]).toEqual([[10], [0]]);
  });

  it("conta le prime N dopo aver tolto le altre, come VBA", () => {
    expect(planDeletions([1, 5], 2)).toEqual([0, 1, 2, 5]);
    expect(planDeletions([3, 3, 1], 0)).toEqual([1, 3]);
  });

  it("righe parzialmente vuote: verifica standard e avanzata", () => {
    const grid = {
      values: [["", ""], ["x", ""], ["x", " \u00a0"], ["x", ""], ["", "y"], ["x", 0]],
      formulas: [["", ""], ["x", ""], ["x", " \u00a0"], ["x", '=""'], ["", "y"], ["x", 0]],
    };
    expect(partiallyEmptyRows(grid, { columns: [1], hasHeader: true, advanced: false })).toEqual([1]);
    expect(partiallyEmptyRows(grid, { columns: [1], hasHeader: true, advanced: true })).toEqual([1, 2, 3]);
    expect(partiallyEmptyRows(grid, { columns: [0, 1], hasHeader: false, advanced: false })).toEqual([0]);
    expect(partiallyEmptyRows(grid, { columns: [], hasHeader: false, advanced: false })).toEqual([]);
  });
});

describe("inserimento di righe e colonne", () => {
  it("ogni N righe, senza aggiungere righe in fondo", () => {
    expect(planInsertions(rows("h", 1, 2, 3, 4), base)).toEqual([{ from: 1, after: 2, count: 1 }]);
  });

  it("il subtotale dell'ultimo blocco va in fondo, il riempimento solo se il blocco è completo", () => {
    const v = rows("h", 1, 2, 3);
    expect(planInsertions(v, { ...base, extra: "subtotal" }).map((x) => x.after)).toEqual([2, 3]);
    expect(planInsertions(v, { ...base, extra: "fill" }).map((x) => x.after)).toEqual([2]);
    expect(planInsertions([...v, [4]], { ...base, extra: "fill" }).map((x) => x.after)).toEqual([2, 4]);
  });

  it("a ogni cambiamento", () => {
    const v = rows("h", "a", "a", "b", "a");
    expect(planInsertions(v, { ...base, where: "change", count: 3 })).toEqual([
      { from: 1, after: 2, count: 3 },
      { from: 3, after: 3, count: 3 },
    ]);
    expect(planInsertions(v, { ...base, where: "change", extra: "subtotal" })).toHaveLength(3);
  });

  it("numero di righe preso da una colonna", () => {
    const v = rows("h", 2, 0, "testo", "3", "");
    expect(planInsertions(v, { ...base, where: "count" })).toEqual([{ from: 1, after: 1, count: 2 }, { from: 4, after: 4, count: 3 }]);
    expect(planInsertions(v, { ...base, where: "count", minusOne: true }).map((x) => x.count)).toEqual([1, 2]);
  });

  it("somma solo le colonne di numeri", () => {
    const grid = {
      values: [["h", "q", "data", "testo", "k"], ["a", 1, 45000, "x", 7]],
      numberFormats: [["General", "General", "General", "General", "General"], ["General", "0.00", "dd/mm/yyyy", "General", "General"]],
    };
    expect(subtotalLines(grid, { header: 1, where: "change", key: 4 })).toEqual([1]);
    expect(subtotalLines(grid, { header: 1, where: "every", key: 4 })).toEqual([1, 4]);
  });

  it("traspone", () => expect(transpose([[1, 2], [3, 4], [5, 6]])).toEqual([[1, 3, 5], [2, 4, 6]]));
});
