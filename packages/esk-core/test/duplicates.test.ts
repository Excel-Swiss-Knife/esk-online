import { describe, expect, it } from "vitest";
import { BASE_COLORS, contiguousBlocksDesc, findDuplicateRows, planHighlight, randomColor, rowsToProcess } from "../src";

const data = [
  ["Nome", "Città", "Età"],
  ["Anna", "Roma", 30],
  ["Luca", "Milano", 25],
  ["Anna", "Roma", 31],
  ["anna", "Roma", 30],
  ["Anna", "Roma", 30],
  ["Luca", "Milano", "25"],
  ["Anna", "Roma", 30],
];

describe("findDuplicateRows", () => {
  it("confronta solo le colonne scelte, salta l'intestazione", () => {
    const r = findDuplicateRows(data, { columns: [0, 1], hasHeader: true });
    expect(r.groups).toEqual([
      { first: 1, dupes: [3, 5, 7], qualified: true },
      { first: 2, dupes: [6], qualified: true },
    ]);
    expect(r.report).toEqual({ totalRows: 7, rowsWithDupes: 2, totalDupeRows: 4, uniqueRows: 3, maxDupes: 3 });
  });

  it("distingue maiuscole e minuscole ma non numero e testo, come VBA", () => {
    const r = findDuplicateRows(data, { columns: [0, 1, 2], hasHeader: true });
    expect(r.groups).toEqual([
      { first: 1, dupes: [5, 7], qualified: true },
      { first: 2, dupes: [6], qualified: true },
    ]);
  });

  it("applica la soglia minima di duplicati", () => {
    const r = findDuplicateRows(data, { columns: [0, 1], hasHeader: true, minDupes: 2 });
    expect(r.groups.map((g) => g.qualified)).toEqual([true, false]);
    expect(r.report.rowsWithDupes).toBe(1);
    expect(r.report.totalDupeRows).toBe(4); // il totale conta tutti i gruppi, come in VBA
  });

  it("senza intestazione confronta anche la prima riga", () => {
    const r = findDuplicateRows([["a"], ["a"]], { columns: [0], hasHeader: false });
    expect(r.groups).toEqual([{ first: 0, dupes: [1], qualified: true }]);
  });
});

describe("azioni", () => {
  const r = findDuplicateRows(data, { columns: [0, 1], hasHeader: true });

  it("righe da cancellare o eliminare", () => {
    expect(rowsToProcess(r, true)).toEqual([3, 5, 6, 7]);
    expect(rowsToProcess(r, false)).toEqual([1, 2, 3, 5, 6, 7]);
  });

  it("blocchi contigui dal basso", () => {
    expect(contiguousBlocksDesc([1, 2, 3, 5, 6, 9])).toEqual([[9, 1], [5, 2], [1, 3]]);
  });

  it("evidenzia con colori base diversi per gruppo", () => {
    const p = planHighlight(r, { keepFirst: true, differentColors: true, color: "#FFFF00" });
    expect(p).toEqual([
      { row: 1, color: BASE_COLORS[0] },
      { row: 3, color: BASE_COLORS[0] },
      { row: 5, color: BASE_COLORS[0] },
      { row: 7, color: BASE_COLORS[0] },
      { row: 2, color: BASE_COLORS[1] },
      { row: 6, color: BASE_COLORS[1] },
    ]);
  });

  it("evidenzia con un solo colore senza la prima riga", () => {
    const p = planHighlight(r, { keepFirst: false, differentColors: false, color: "#FFFF00" });
    expect(p.map((x) => x.row)).toEqual([3, 5, 7, 6]);
  });

  it("colori casuali nell'intervallo 75-220", () => {
    expect(randomColor(() => 0)).toBe("#4B4B4B");
    expect(randomColor(() => 1)).toBe("#DCDCDC");
  });
});
