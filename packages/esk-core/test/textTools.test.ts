import { describe, expect, it } from "vitest";
import {
  ANSI_CHARS, addText, addTextTransform, caseTransform, charCodesOf, convertAccents, convertCase, extractText, extractTransform,
  planCells, replaceCharsTransform, type AddTextOptions, type CellTransform, type ExtractOptions, type Grid,
} from "../src";

const run = (fn: CellTransform, value: string | number | boolean, formula?: string, extra: Partial<Grid> = {}) =>
  planCells({ values: [[value]], formulas: [[formula ?? value]], ...extra }, fn)[0];

describe("Converti maiuscole/minuscole", () => {
  it("tutte le modalità", () => {
    expect(convertCase("Città d'Arte", "upper")).toBe("CITTÀ D'ARTE");
    expect(convertCase("CIAO Mondo", "lower")).toBe("ciao mondo");
    expect(convertCase("MARIO d'amato è", "proper")).toBe("Mario D'amato È");
    expect(convertCase("mario d'amato", "proper", true)).toBe("Mario D'Amato");
    expect(convertCase("cIAO MONDO", "first")).toBe("Ciao mondo");
    expect(convertCase("Ciao 1", "invert")).toBe("cIAO 1");
  });
  it("mantiene le formule solo dove possibile, senza raddoppiarle", () => {
    const o = { mode: "upper" as const, afterPunctuation: false, keepFormulas: true };
    expect(run(caseTransform(o), "ab", "=A1&B1").formula).toBe("=UPPER(A1&B1)");
    expect(run(caseTransform(o), "AB", "=UPPER(A1)")).toBeUndefined();
    expect(run(caseTransform({ ...o, mode: "invert" }), "ab", "=A1").value).toBe("AB");
  });
  it("salta numeri e testi numerici", () => {
    expect(run(caseTransform({ mode: "upper", afterPunctuation: false, keepFormulas: false }), "1e5")).toBeUndefined();
  });
});

describe("Vocali accentate", () => {
  it("nelle tre direzioni, anche con maiuscole e minuscole insieme", () => {
    expect(convertAccents("È perché", "toApostrophe")).toBe("E' perche'");
    expect(convertAccents("È già così", "toPlain")).toBe("E gia cosi");
    expect(convertAccents("E' perche' l'altro", "toAccent")).toBe("È perchè l'altro");
  });
});

describe("Aggiungi testo", () => {
  const o: AddTextOptions = { before: "", after: "", middle: "none", middleText: "", position: 1, ignoreEmpty: true, keepFormulas: false };
  it("prima, dopo, in posizione e tra i caratteri", () => {
    expect(addText("abc", { ...o, before: "<", after: ">" })).toBe("<abc>");
    expect(addText("abc", { ...o, middle: "position", middleText: "-", position: 2 })).toBe("ab-c");
    expect(addText("abc", { ...o, middle: "between", middleText: "-", before: "x" })).toBe("xa-b-c");
  });
  it("formule con CONCATENATE e virgolette raddoppiate", () => {
    expect(run(addTextTransform({ ...o, before: 'a"', after: "z", keepFormulas: true }), 5, "=A1").formula).toBe('=CONCATENATE("a""",A1,"z")');
  });
  it("celle vuote e zeri davanti ai numeri", () => {
    expect(run(addTextTransform({ ...o, before: "x" }), "")).toBeUndefined();
    expect(run(addTextTransform({ ...o, before: "x", ignoreEmpty: false }), "").value).toBe("x");
    expect(run(addTextTransform({ ...o, before: "00" }), 12).value).toBe("'0012");
  });
});

describe("Estrai caratteri", () => {
  const o: ExtractOptions = { mode: "left", count: 2, from: 2, to: 3, match: "-", separator: "" };
  it("tutte le modalità", () => {
    expect(extractText("abcd", o)).toBe("ab");
    expect(extractText("abcd", { ...o, mode: "right" })).toBe("cd");
    expect(extractText("abcd", { ...o, mode: "right", count: 0 })).toBe("");
    expect(extractText("abcd", { ...o, mode: "mid" })).toBe("bc");
    expect(extractText("abcd", { ...o, mode: "mid", to: null })).toBe("bcd");
    expect(extractText("a-b-c", { ...o, mode: "before" })).toBe("a");
    expect(extractText("a-b-c", { ...o, mode: "after" })).toBe("b-c");
    expect(extractText("abc", { ...o, mode: "after" })).toBe("abc");
    expect(extractText("a12b34c", { ...o, mode: "numbers", separator: "/" })).toBe("12/34");
    expect(extractText("a12b34c", { ...o, mode: "text", separator: "/" })).toBe("a/b/c");
  });
  it("le cifre estratte restano testo", () => {
    expect(run(extractTransform({ ...o, mode: "numbers" }), "cod. 007").value).toBe("'007");
    expect(run(extractTransform({ ...o, mode: "numbers" }), "abc").value).toBe("");
  });
});

describe("Cancella/sostituisci caratteri", () => {
  it("il set ANSI ha 256 caratteri distinti", () => {
    expect(new Set(ANSI_CHARS).size).toBe(256);
    expect(ANSI_CHARS[128]).toBe("€");
    expect(ANSI_CHARS[159]).toBe("Ÿ");
    expect(ANSI_CHARS[232]).toBe("è");
  });
  it("cancella, sostituisce in un solo passaggio e toglie l'Unicode", () => {
    expect(run(replaceCharsTransform({ codes: charCodesOf("digits"), replacement: "", removeUnicode: false }), "a1b2").value).toBe("ab");
    expect(run(replaceCharsTransform({ codes: [97, 98], replacement: "b", removeUnicode: false }), "abc").value).toBe("bbc");
    expect(run(replaceCharsTransform({ codes: [], replacement: "", removeUnicode: true }), "ok 😀 € è").value).toBe("ok  € è");
  });
});
