import { describe, expect, it } from "vitest";
import { joinTooLong, joinWrites, mergeSubsFile, planCells, planJoin, recodeTransform, serializeSubs, type JoinOptions } from "../src";

describe("Ricodifica", () => {
  const swap = [{ from: "3", to: "4" }, { from: "4", to: "3" }];
  it("scambia i valori in una sola operazione", () => {
    const whole = recodeTransform({ subs: swap, wholeCell: true, caseSensitive: false });
    expect(planCells({ values: [[3, 4, 34]] }, whole).map((w) => w.value)).toEqual([4, 3]);
    const part = recodeTransform({ subs: swap, wholeCell: false, caseSensitive: false });
    expect(planCells({ values: [["a3b4", 34]] }, part).map((w) => w.value)).toEqual(["a4b3", 43]);
  });
  it("maiuscole, segnaposto e caratteri speciali delle regex", () => {
    const f = (subs: Array<{ from: string; to: string }>, wholeCell: boolean, caseSensitive: boolean, v: string) =>
      planCells({ values: [[v]] }, recodeTransform({ subs, wholeCell, caseSensitive }))[0]?.value;
    expect(f([{ from: "si", to: "Sì" }], true, false, "SI")).toBe("Sì");
    expect(f([{ from: "si", to: "Sì" }], true, true, "SI")).toBeUndefined();
    expect(f([{ from: "{null}", to: "n.d." }], true, false, "")).toBe("n.d.");
    expect(f([{ from: "{null}", to: "x" }], false, false, "abc")).toBeUndefined();
    expect(f([{ from: "{CR}", to: "{SP}" }], false, false, "a\nb")).toBe("a b");
    expect(f([{ from: "(a.", to: "$1" }], false, false, "x(A.y")).toBe("x$1y");
  });
  it("file .sub di ESK desktop", () => {
    const text = serializeSubs(swap);
    expect(text).toBe("3<-esk_replace->4\r\n4<-esk_replace->3\r\n");
    expect(mergeSubsFile([{ from: "3", to: "9" }], text)).toEqual([{ from: "3", to: "9" }, { from: "4", to: "3" }]);
  });
});

describe("Concatena", () => {
  const values = [["a", "", "c"], ["d", 1.5, "f"], ["x", "y", "z"]];
  const o: JoinOptions = { axis: "columns", delimiter: ";{sp}", ignoreEmpty: true, originals: "clear", inPlace: true };
  it("colonne sul posto", () => {
    const p = planJoin({ values }, o);
    expect(p.results.map((r) => r.text)).toEqual(["a; c", "d; 1,5; f", "x; y; z"]);
    expect(p.clear.map((w) => [w.row, w.col])).toEqual([[0, 2], [1, 1], [1, 2], [2, 1], [2, 2]]);
    expect(joinWrites(p, "columns")[1]).toEqual({ row: 1, col: 0, value: "'d; 1,5; f" });
  });
  it("righe, con celle vuote ed eliminazione", () => {
    const p = planJoin({ values }, { ...o, axis: "rows", ignoreEmpty: false, originals: "delete", delimiter: "|" });
    expect(p.results.map((r) => r.text)).toEqual(["a|d|x", "|1,5|y", "c|f|z"]);
    expect(p.remove).toEqual([1, 2]);
    expect(planJoin({ values }, { ...o, originals: "delete", inPlace: false }).remove).toEqual([0, 1, 2]);
  });
  it("righe e colonne nascoste restano intatte", () => {
    const p = planJoin({ values, hidden: (r, c) => r === 1 || c === 1 }, { ...o, originals: "delete" });
    expect(p.results).toEqual([{ line: 0, text: "a; c" }, { line: 2, text: "x; z" }]);
    expect(p.remove).toEqual([2]);
  });
  it("segnala i testi troppo lunghi", () => {
    expect(joinTooLong(planJoin({ values: [["a".repeat(30000), "b".repeat(3000)]] }, o))).toBe(true);
  });
});
