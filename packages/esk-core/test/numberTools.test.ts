import { describe, expect, it } from "vitest";
import { addLeadingZeros, isTooLongNumber, leadingZerosTransform, parseNumber, planCells, roundNumber, roundTransform, textToNumberTransform } from "../src";

describe("Testo in numeri", () => {
  it("separatori italiani, inglesi e personalizzati", () => {
    expect(parseNumber("1.234,56", ",", ".")).toBe(1234.56);
    expect(parseNumber("1,234.56", ".", ",")).toBe(1234.56);
    expect(parseNumber("1234,5", ",", ".")).toBe(1234.5);
    expect(parseNumber("1'234", ",", "'")).toBe(1234);
    expect(parseNumber("1\u00a0234,5", ",", " ")).toBe(1234.5);
    expect(parseNumber("12", ",", "")).toBe(12);
  });
  it("segni, valuta e percentuali", () => {
    expect(parseNumber(" -5 ", ",", ".")).toBe(-5);
    expect(parseNumber("5-", ",", ".")).toBe(-5);
    expect(parseNumber("€ 5,20", ",", ".")).toBe(5.2);
    expect(parseNumber("7%", ",", ".")).toBe(0.07);
  });
  it("rifiuta ciò che non è un numero", () => {
    for (const s of ["", "abc", "192.168.1.1", "1.23", "-", ",", "01/02/2026", "1,2,3"]) expect(parseNumber(s, ",", ".")).toBeNull();
  });
  it("lascia testo i codici con più di 15 cifre, che Excel troncherebbe", () => {
    const o = { direction: "toNumber", decimal: ",", thousands: "." } as const;
    const values = ["1234567890123456789", "1234567890123456", "1.234.567.890.123.456", "123456789012345", "000000000000000012", "0,12345678901234567890", "abc"];
    const left: number[] = [];
    const transform = textToNumberTransform(o);
    const changes = planCells({ values: values.map((v) => [v]) }, (cell) => {
      if (isTooLongNumber(cell, o)) left.push(values.indexOf(cell.value as string));
      return transform(cell);
    });
    expect(changes.map((w) => [w.row, w.value])).toEqual([[3, 123456789012345], [4, 12], [5, 0.12345678901234568]]);
    expect(left).toEqual([0, 1, 2]);
  });
  it("converte nei due sensi", () => {
    const toNum = textToNumberTransform({ direction: "toNumber", decimal: ",", thousands: "." });
    expect(planCells({ values: [["1,5", 3, "x"]], numberFormats: [["@", "General", "@"]] }, toNum)).toMatchObject([{ col: 0, value: 1.5, numberFormat: "General" }]);
    const toText = textToNumberTransform({ direction: "toText", decimal: ",", thousands: "." });
    expect(planCells({ values: [[1.5, "x"]] }, toText)).toMatchObject([{ col: 0, value: "'1,5" }]);
  });
});

describe("Zeri iniziali", () => {
  it("riempie fino a N cifre", () => {
    expect(addLeadingZeros("12", 5)).toBe("00012");
    expect(addLeadingZeros("123456", 5)).toBe("123456");
    expect(addLeadingZeros("-5", 4)).toBe("-005");
  });
  it("celle vuote e di testo", () => {
    const grid = { values: [[7, "", "ab"]] };
    expect(planCells(grid, leadingZerosTransform({ digits: 3, ignoreEmpty: true, ignoreText: true })).map((w) => w.value)).toEqual(["'007"]);
    expect(planCells(grid, leadingZerosTransform({ digits: 3, ignoreEmpty: false, ignoreText: true })).map((w) => w.value)).toEqual(["'007", "'000"]);
    expect(planCells(grid, leadingZerosTransform({ digits: 3, ignoreEmpty: true, ignoreText: false })).map((w) => w.value)).toEqual(["'007", "'0ab"]);
  });
});

describe("Arrotonda", () => {
  it("come le funzioni di Excel", () => {
    expect(roundNumber(1.005, 2, "standard")).toBe(1.01);
    expect(roundNumber(-2.5, 0, "standard")).toBe(-3);
    expect(roundNumber(2.341, 2, "up")).toBe(2.35);
    expect(roundNumber(-2.341, 2, "up")).toBe(-2.35);
    expect(roundNumber(0.1 + 0.2, 2, "up")).toBe(0.3);
    expect(roundNumber(-2.349, 2, "down")).toBe(-2.34);
    expect(roundNumber(4.35, 2, "truncate")).toBe(4.35);
    expect(roundNumber(1e-7, 2, "standard")).toBe(0);
    expect(roundNumber(1.5e22, 2, "standard")).toBe(1.5e22);
  });
  it("formule, formato e date", () => {
    const o = { mode: "up" as const, decimals: 1, keepFormulas: true, changeFormat: true };
    expect(planCells({ values: [[1.23]], formulas: [["=A1/2"]] }, roundTransform(o))).toMatchObject([{ formula: "=ROUNDUP(A1/2,1)", numberFormat: "#,##0.0" }]);
    const same = planCells({ values: [[1.5]], numberFormats: [["General"]] }, roundTransform(o));
    expect(same).toMatchObject([{ numberFormat: "#,##0.0" }]);
    expect(same[0].value).toBeUndefined();
    expect(planCells({ values: [[46378.55]], numberFormats: [["dd/mm/yyyy hh:mm"]] }, roundTransform(o))).toEqual([]);
  });
});
