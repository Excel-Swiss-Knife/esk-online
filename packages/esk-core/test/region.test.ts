import { describe, expect, it } from "vitest";
import { columnIndex, columnLetter, currentRegion, groupRuns, intersect } from "../src";

describe("currentRegion", () => {
  const v = [
    ["", "", "", "", ""],
    ["", "a", "b", "", "x"],
    ["", "c", "", "", ""],
    ["", "", "d", "", ""],
    ["", "", "", "", ""],
  ];
  it("si espande anche in diagonale fino a righe e colonne vuote", () => {
    expect(currentRegion(v, 1, 1)).toEqual({ row: 1, col: 1, rows: 3, cols: 2 });
  });
  it("cella isolata", () => {
    expect(currentRegion(v, 1, 4)).toEqual({ row: 1, col: 4, rows: 1, cols: 1 });
  });
});

describe("utilità", () => {
  it("lettere di colonna", () => {
    expect([0, 25, 26, 701, 702].map(columnLetter)).toEqual(["A", "Z", "AA", "ZZ", "AAA"]);
    expect(columnIndex("AA")).toBe(26);
  });
  it("intersezione", () => {
    expect(intersect({ row: 0, col: 0, rows: 5, cols: 5 }, { row: 3, col: 3, rows: 5, cols: 5 })).toEqual({ row: 3, col: 3, rows: 2, cols: 2 });
    expect(intersect({ row: 0, col: 0, rows: 1, cols: 1 }, { row: 3, col: 3, rows: 1, cols: 1 })).toBeNull();
  });
  it("raggruppa scritture contigue", () => {
    const runs = groupRuns([{ row: 0, col: 2 }, { row: 0, col: 0 }, { row: 0, col: 1 }, { row: 1, col: 1 }]);
    expect(runs.map((r) => r.length)).toEqual([3, 1]);
  });
});
