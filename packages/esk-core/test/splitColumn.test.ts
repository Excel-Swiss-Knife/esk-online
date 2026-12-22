import { describe, expect, it } from "vitest";
import { planSplit, planSplitWrites, resolveSpecialTokens, sortByLenDesc, tokenize, type SplitOptions } from "../src";

describe("tokenize", () => {
  it("divide con più delimitatori di lunghezza diversa", () => {
    const d = sortByLenDesc(["-", "--", ";"]);
    expect(tokenize("a--b;c-d", d, true)).toEqual(["a", "b", "c", "d"]);
  });
  it("mantiene il delimitatore all'inizio del token successivo", () => {
    expect(tokenize("a;b;c", [";"], false)).toEqual(["a", ";b", ";c"]);
  });
  it("conserva i token vuoti in mezzo e alla fine", () => {
    expect(tokenize("a;;b;", [";"], true)).toEqual(["a", "", "b", ""]);
  });
  it("conserva il token vuoto iniziale (differenza voluta da VBA)", () => {
    expect(tokenize(";a;b", [";"], true)).toEqual(["", "a", "b"]);
  });
  it("testo senza delimitatori resta intero", () => {
    expect(tokenize("abc", [";"], true)).toEqual(["abc"]);
    expect(tokenize("", [";"], true)).toEqual([""]);
  });
  it("risolve i caratteri speciali", () => {
    expect(resolveSpecialTokens("{sp}{TAB}{CRLF}{CR}{LF}")).toBe(" \t\n\n\n");
    expect(tokenize("a b\tc", sortByLenDesc(["{sp}", "{TAB}"].map(resolveSpecialTokens)), true)).toEqual(["a", "b", "c"]);
  });
});

describe("planSplit", () => {
  const base: SplitOptions = { delimiters: [","], deleteDelims: true, keepOriginal: false, insertCols: false, overwrite: true };
  const col = [["a,b,c"], ["d"], [42], ["#N/D"]];

  it("riempie fino al numero massimo di token e lascia vuote le celle in errore", () => {
    const p = planSplit(col, base, [false, false, false, true]);
    expect(p.tokensMax).toBe(3);
    expect(p.tokens).toEqual([
      ["a", "b", "c"],
      ["d", "", ""],
      ["42", "", ""],
      ["", "", ""],
    ]);
  });

  it("calcola le colonne da inserire", () => {
    expect(planSplit(col, { ...base, insertCols: true }).extraCols).toBe(2);
    expect(planSplit(col, { ...base, insertCols: true, keepOriginal: true }).extraCols).toBe(3);
    expect(planSplit(col, { ...base, keepOriginal: true }).targetColOffset).toBe(1);
  });

  it("senza sovrascrivere scrive solo nelle celle vuote, ma sempre nella colonna originale", () => {
    const opts = { ...base, overwrite: false };
    const p = planSplit([["a,b"], ["c,d"]], opts);
    const writes = planSplitWrites(p, opts, [
      ["a,b", "X"],
      ["c,d", ""],
    ]);
    expect(writes).toEqual([
      { row: 0, col: 0, value: "a" },
      { row: 1, col: 0, value: "c" },
      { row: 1, col: 1, value: "d" },
    ]);
  });
});

it("A capo divide sia Alt+Invio (LF) sia CRLF", () => {
  const opts = { delimiters: ["{CRLF}"], deleteDelims: true, keepOriginal: false, insertCols: true, overwrite: false };
  expect(planSplit([["a\nb"], ["c\r\nd"]], opts).tokens).toEqual([["a", "b"], ["c", "d"]]);
});
