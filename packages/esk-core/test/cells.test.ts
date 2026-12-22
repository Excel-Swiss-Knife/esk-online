import { describe, expect, it } from "vitest";
import { asInput, groupBlocks, isDateFormat, looksNumeric, planCells, planTrim, readCell, type Grid } from "../src";

describe("asInput", () => {
  it("riconosce i numeri nel formato locale", () => {
    expect(asInput("12")).toBe(12);
    expect(asInput("-3,5")).toBe(-3.5);
    expect(asInput("3.5", ".")).toBe(3.5);
  });
  it("mantiene come testo ciò che Excel altererebbe", () => {
    expect(asInput("007")).toBe("'007");
    expect(asInput("1.234")).toBe("'1.234");
    expect(asInput("12345678901234567")).toBe("'12345678901234567");
  });
  it("non lascia nascere formule dal testo", () => {
    expect(asInput("=abc")).toBe("'=abc");
    expect(asInput("-abc")).toBe("'-abc");
    expect(asInput("@casa")).toBe("'@casa");
    expect(asInput("abc")).toBe("abc");
  });
});

describe("readCell", () => {
  const grid: Grid = {
    values: [[46378, 1.5, true, "=x"]],
    formulas: [[46378, "=3/2", true, "=x"]],
    text: [["22/12/2026", "1,50", "VERO", "=x"]],
    numberFormats: [["dd/mm/yyyy", "0.00", "General", "General"]],
  };
  it("usa il testo visualizzato per le date e la virgola per i numeri", () => {
    expect(readCell(grid, 0, 0)).toMatchObject({ text: "22/12/2026", isDate: true });
    expect(readCell(grid, 0, 1)).toMatchObject({ text: "1,5", formula: "=3/2", isDate: false });
    expect(readCell(grid, 0, 2).text).toBe("VERO");
  });
  it("un testo che inizia con = non è una formula", () => {
    expect(readCell(grid, 0, 3).formula).toBeUndefined();
  });
  it("ricostruisce la data se la colonna è troppo stretta", () => {
    expect(readCell({ ...grid, text: [["####"]] }, 0, 0).text).toBe("22/12/2026");
  });
  it("distingue i formati di data", () => {
    expect(isDateFormat("m/d/yyyy")).toBe(true);
    expect(isDateFormat("[h]:mm")).toBe(true);
    expect(isDateFormat('#,##0 "mesi"')).toBe(false);
    expect(isDateFormat("[Red]0.00")).toBe(false);
  });
});

describe("planCells", () => {
  it("salta errori e celle nascoste e restituisce solo i cambiamenti", () => {
    const plan = planCells(
      { values: [["a", "#N/D"], ["b", "C"]], errors: [[false, true], [false, false]], hidden: (r) => r === 5 },
      (c) => c.text.toUpperCase(),
    );
    expect(plan.map((w) => [w.row, w.col, w.value])).toEqual([[0, 0, "A"], [1, 0, "B"]]);
    expect(planCells({ values: [["a"], ["b"]], hidden: (r) => r === 0 }, (c) => c.text.toUpperCase())).toHaveLength(1);
  });
});

it("looksNumeric", () => {
  expect(["12", "1e5", "-3,2", "1.234,5"].every(looksNumeric)).toBe(true);
  expect(["", "e", "12a", "-"].some(looksNumeric)).toBe(false);
});

it("groupBlocks unisce righe consecutive con le stesse colonne", () => {
  const cells = [0, 1, 2, 4].flatMap((row) => [1, 2].map((col) => ({ row, col })));
  const blocks = groupBlocks(cells);
  expect(blocks.map((b) => [b.row, b.col, b.items.length, b.items[0].length])).toEqual([[0, 1, 3, 2], [4, 1, 1, 2]]);
  expect(groupBlocks(cells, 4)).toHaveLength(3);
});

it("Elimina spazi: celle nascoste e testi che sembrano formule", () => {
  expect(planTrim([[" a "], [" b "]], [[" a "], [" b "]], { mode: "all" }, (r) => r === 0)).toEqual([{ row: 1, col: 0, value: "b" }]);
  expect(planTrim([[" -abc"]], [[" -abc"]], { mode: "all" })[0].value).toBe("'-abc");
  expect(planTrim([[" -12"]], [[" -12"]], { mode: "all" })[0].value).toBe("-12");
});
