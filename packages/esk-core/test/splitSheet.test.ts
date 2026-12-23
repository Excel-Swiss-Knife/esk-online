import { describe, expect, it } from "vitest";
import { groupByValue, pairRuns, piecesByStep, piecesByValue, readCell, visibleIndexes, type CellValue } from "../src";

const cellsOf = (values: CellValue[]) => values.map((_, i) => readCell({ values: values.map((v) => [v]) }, i, 0));
const all = (n: number) => visibleIndexes(n, () => false);

describe("groupByValue", () => {
  it("non distingue maiuscole e minuscole e salta le intestazioni", () => {
    const g = groupByValue(cellsOf(["Città", "Roma", "Bari", "ROMA"]), all(4), 1);
    expect(g.map((x) => [x.label, x.lines])).toEqual([["Bari", [2]], ["Roma", [1, 3]]]);
  });
  it("ordina i numeri per valore, poi i testi, poi le celle vuote", () => {
    const g = groupByValue(cellsOf(["b", "", 10, 9, "a"]), all(5), 0);
    expect(g.map((x) => x.label)).toEqual(["9", "10", "a", "b", ""]);
  });
  it("ordina le date per data e usa il testo visualizzato", () => {
    const grid = { values: [[46054], [46023]], text: [["01/02/2026"], ["01/01/2026"]], numberFormats: [["dd/mm/yyyy"], ["dd/mm/yyyy"]] };
    const g = groupByValue([readCell(grid, 0, 0), readCell(grid, 1, 0)], all(2), 0);
    expect(g.map((x) => x.label)).toEqual(["01/01/2026", "01/02/2026"]);
  });
  it("ignora le righe nascoste", () => {
    const g = groupByValue(cellsOf(["h", "a", "b", "a"]), visibleIndexes(4, (i) => i === 2), 1);
    expect(g.map((x) => x.label)).toEqual(["a"]);
  });
});

describe("parti", () => {
  const ctx = { axis: "rows" as const, headers: 1, visibleRows: all(6), visibleCols: [0, 2, 3] };
  it("ripete l'intestazione e toglie la colonna usata per dividere", () => {
    const p = piecesByValue(ctx, [{ key: "a", label: "a", lines: [2, 4] }], 2, true);
    expect(p).toEqual([{ label: "a", rows: [0, 2, 4], cols: [0, 3] }]);
  });
  it("divide ogni N righe, con l'ultima parte più corta", () => {
    expect(piecesByStep(ctx, 2).map((p) => p.rows)).toEqual([[0, 1, 2], [0, 3, 4], [0, 5]]);
  });
  it("divide per colonne", () => {
    const p = piecesByStep({ axis: "columns", headers: 1, visibleRows: [0, 1], visibleCols: all(4) }, 2);
    expect(p).toEqual([{ rows: [0, 1], cols: [0, 1, 2] }, { rows: [0, 1], cols: [0, 3] }]);
  });
  it("nessuna parte se c'è solo l'intestazione o se si toglie l'unica colonna", () => {
    expect(piecesByStep({ ...ctx, visibleRows: [0] }, 2)).toEqual([]);
    expect(piecesByValue({ ...ctx, visibleCols: [2] }, [{ key: "a", label: "a", lines: [1] }], 2, true)).toEqual([]);
  });
});

describe("pairRuns", () => {
  it("unisce le linee consecutive sia in partenza sia in arrivo", () => {
    expect(pairRuns([0, 1, 4, 5])).toEqual([{ src: 0, dst: 0, count: 2 }, { src: 4, dst: 2, count: 2 }]);
    expect(pairRuns([0, 1, 2], [5, 7, 8])).toEqual([{ src: 0, dst: 5, count: 1 }, { src: 1, dst: 7, count: 2 }]);
  });
});
