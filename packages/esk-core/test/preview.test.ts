import { describe, expect, it } from "vitest";
import {
  buildCellsPreview,
  buildDuplicateRowsPreview,
  buildSplitPreview,
  caseTransform,
  diffParts,
  planCells,
  planHighlight,
  planSplitPreview,
  trimChanges,
  findDuplicateRows,
  type DuplicatesPreviewOptions,
  type PreviewCell,
  type SplitOptions,
} from "../src";

const text = (c: PreviewCell) => c.parts.map((p) => p.text).join("");
const removed = (c: PreviewCell) => c.parts.filter((p) => p.mark === "removed").map((p) => p.text);

describe("diffParts", () => {
  it("segna solo i pezzi che cambiano", () => {
    const d = diffParts("  Mario   Rossi ", "Mario Rossi");
    expect(d.before.filter((p) => p.mark).map((p) => p.text).join("")).toBe("     ");
    expect(d.before.map((p) => p.text).join("")).toBe("  Mario   Rossi ");
    expect(d.after).toEqual([{ text: "Mario Rossi" }]);
  });
  it("con testi molto diversi segna tutto il pezzo", () => {
    expect(diffParts("abc", "xyz")).toEqual({ before: [{ text: "abc", mark: "removed" }], after: [{ text: "xyz", mark: "added" }] });
  });
  it("regge testi uguali, vuoti e lunghissimi", () => {
    expect(diffParts("a", "a")).toEqual({ before: [{ text: "a" }], after: [{ text: "a" }] });
    expect(diffParts("", "a")).toEqual({ before: [], after: [{ text: "a", mark: "added" }] });
    const long = diffParts("x".repeat(30000), "y".repeat(30000));
    expect(long.before).toEqual([{ text: "x".repeat(300), mark: "removed" }, { text: "…" }]);
  });
});

describe("anteprima cella per cella", () => {
  const grid = {
    values: [["  a  ", "ok"], [" b ", " c "]],
    formulas: [["  a  ", "ok"], ['=" b "', " c "]],
  };
  it("Elimina spazi: indirizzi, conteggi e formule che diventano valori", () => {
    const p = buildCellsPreview(grid, trimChanges(grid, { mode: "all" }), { row: 4, col: 1 });
    expect(p.changed).toBe(3);
    expect(p.lostFormulas).toBe(1);
    expect(p.table.rows.map((r) => [r.label, ...r.cells.map(text)])).toEqual([
      ["B5", "  a  ", "a"],
      ["B6", " b ", "b"],
      ["C6", " c ", "c"],
    ]);
  });
  it("Elimina spazi: con le formule mantenute mostra la formula", () => {
    const p = buildCellsPreview(grid, trimChanges(grid, { mode: "all", keepFormulas: true }), { row: 0, col: 0 });
    expect(p.lostFormulas).toBe(0);
    expect(p.table.rows[1].cells.map(text)).toEqual(['=" b "', '=TRIM(" b ")']);
  });
  it("limita le righe e dice quante mancano", () => {
    const many = { values: Array.from({ length: 80 }, () => ["x"]) };
    const p = buildCellsPreview(many, planCells(many, caseTransform({ mode: "upper", afterPunctuation: false, keepFormulas: false })), { row: 0, col: 0 });
    expect([p.table.rows.length, p.table.more, p.changed]).toEqual([50, 30, 80]);
  });
});

describe("anteprima di Dividi colonna", () => {
  const base: SplitOptions = { delimiters: ["-", ";"], deleteDelims: true, keepOriginal: false, insertCols: true, overwrite: false };
  const grid = { values: [["a;b-c"], ["d"]] };
  const build = (o: SplitOptions, existing?: (string | number)[][]) => buildSplitPreview(grid, planSplitPreview(grid, o), o, { row: 1, col: 2 }, existing);

  it("mostra separatori tolti, colonne nuove e risultato", () => {
    const p = build(base);
    expect(p.table.columns.map((c) => `${c.label}:${c.kind}`)).toEqual(["C:before", "C:after", "D:new", "E:new"]);
    expect(p.table.rows[0].cells.map(text)).toEqual(["a;b-c", "a", "b", "c"]);
    expect(removed(p.table.rows[0].cells[0])).toEqual([";", "-"]);
    expect([p.firstCol, p.lastCol, p.insertedCols]).toEqual(["C", "E", 2]);
  });
  it("separatori ripetuti o ai lati", () => {
    const g = { values: [[";a;;b;"]] };
    const o = { ...base, delimiters: [";"] };
    const row = buildSplitPreview(g, planSplitPreview(g, o), o, { row: 0, col: 0 }).table.rows[0];
    expect(row.cells.map(text)).toEqual([";a;;b;", "", "a", "", "b", ""]);
    expect(removed(row.cells[0]).join("")).toBe(";;;;");
  });
  it("col testo originale mantenuto il risultato parte dalla colonna dopo", () => {
    const p = build({ ...base, keepOriginal: true });
    expect([p.firstCol, p.lastCol, p.insertedCols]).toEqual(["D", "F", 3]);
  });
  it("senza inserire colonne segnala le celle già piene", () => {
    const existing = [["a;b-c", "X", ""], ["d", "Y", 0]];
    const keep = build({ ...base, insertCols: false }, existing);
    expect([keep.skipped, keep.overwritten]).toEqual([1, 0]);
    expect(keep.table.rows[0].cells[2]).toEqual({ parts: [{ text: "X" }], state: "kept" });
    const over = build({ ...base, insertCols: false, overwrite: true }, existing);
    expect([over.skipped, over.overwritten]).toEqual([0, 3]);
    expect(over.table.rows[0].cells[2]).toEqual({ parts: [{ text: "b" }], state: "overwritten" });
  });
});

describe("anteprima di Righe duplicate", () => {
  const values = [
    ["Nome", "Città"],
    ["Anna", "Roma"],
    ["Luca", "Bari"],
    ["Anna", "Roma"],
    ["Luca", "Pisa"],
  ];
  const base: DuplicatesPreviewOptions = { columns: [0, 1], hasHeader: true, action: "delete", keepFirst: true, differentColors: false, color: "#FFFF00" };
  const build = (o: Partial<DuplicatesPreviewOptions>) => buildDuplicateRowsPreview({ values }, { ...base, ...o }, { row: 0, col: 0 });

  it("elenca i gruppi e segna le righe che spariscono", () => {
    const p = build({});
    expect(p.table.columns.map((c) => c.label)).toEqual(["Nome", "Città"]);
    expect(p.table.rows.map((r) => [r.label, r.removed])).toEqual([["2", false], ["4", true]]);
    expect(p.affected).toBe(1);
  });
  it("si aggiorna con le colonne confrontate e l'originale compreso", () => {
    const p = build({ columns: [0], keepFirst: false });
    expect(p.table.rows.map((r) => r.label)).toEqual(["2", "4", "3", "5"]);
    expect(p.affected).toBe(4);
    expect(p.table.columns.map((c) => c.kind)).toEqual(["key", undefined]);
  });
  it("conta le righe vuote, che sono uguali tra loro", () => {
    const p = buildDuplicateRowsPreview({ values: [["a"], [""], [""], ["a"], [""]] }, { ...base, columns: [0], hasHeader: false }, { row: 0, col: 0 });
    expect([p.affected, p.empty]).toEqual([3, 2]);
  });
  it("evidenziare: colora solo le righe previste", () => {
    const p = build({ action: "highlight", keepFirst: false });
    expect(p.table.rows.map((r) => r.cells[0].fill)).toEqual([undefined, "#FFFF00"]);
  });
  it("con molte colonne quelle confrontate ci sono sempre", () => {
    const wide = { values: [Array.from({ length: 30 }, (_, i) => i), Array.from({ length: 30 }, (_, i) => (i === 25 ? 25 : 0))] };
    const p = buildDuplicateRowsPreview(wide, { ...base, hasHeader: false, columns: [25] }, { row: 0, col: 0 });
    expect(p.table.columns).toHaveLength(12);
    expect(p.table.columns[11]).toEqual({ label: "Z", kind: "key" });
  });
  it("i colori oltre quelli base sono uguali a ogni calcolo", () => {
    const many = Array.from({ length: 40 }, (_, i) => [i % 20]);
    const r = findDuplicateRows(many, { columns: [0], hasHeader: false });
    const o = { keepFirst: true, differentColors: true, color: "" };
    expect(planHighlight(r, o)).toEqual(planHighlight(r, o));
    expect(new Set(planHighlight(r, o).map((h) => h.color)).size).toBe(20);
  });
});
