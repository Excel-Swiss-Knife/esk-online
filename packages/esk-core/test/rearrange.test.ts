import { describe, expect, it } from "vitest";
import { compactOrder, mirrorOrder, planRearrange, randomLinesOrder, shuffleOrder, type Matrix, type RearrangeOptions, type SourceTable } from "../src";

/** Applica le scritture e restituisce ciò che si vedrebbe nella barra della formula. */
function apply(formulas: Matrix, from: number[], opts: Partial<RearrangeOptions> = {}, values = formulas, numberFormats?: Matrix) {
  const area = opts.area ?? { row: 0, col: 0, rows: formulas.length, cols: formulas[0].length };
  const plan = planRearrange({ values, formulas, numberFormats }, from, { sheet: "Dati", tables: [], keepFormulas: true, keepFormats: false, ...opts, area });
  const out = formulas.map((r) => [...r]);
  for (const w of plan.writes) out[w.row][w.col] = w.formula ?? w.value ?? "";
  return { out, ...plan };
}
const seq = (...v: number[]) => () => v.shift()!;

describe("ordini", () => {
  it("specchia righe, colonne e gruppi", () => {
    expect(apply([[1, 2, 3], [4, 5, 6]], mirrorOrder(2, 3, "columns")).out).toEqual([[3, 2, 1], [6, 5, 4]]);
    expect(apply([[1, 2], [3, 4], [5, 6]], mirrorOrder(3, 2, "rows")).out).toEqual([[5, 6], [3, 4], [1, 2]]);
    expect(apply([[1, 2, 3, 4, 5, 6]], mirrorOrder(1, 6, "columns", 2)).out).toEqual([[5, 6, 3, 4, 1, 2]]);
    expect(apply([[1, 2, 3, 4, 5, 6]], mirrorOrder(1, 6, "columns", 3)).out).toEqual([[4, 5, 6, 1, 2, 3]]);
  });

  it("compatta nelle quattro direzioni", () => {
    const g: Matrix = [["", "a", ""], ["b", "", ""], ["", "c", "d"]];
    const run = (d: "up" | "down" | "left" | "right") => apply(g, compactOrder(g, d)).out;
    expect(run("up")).toEqual([["b", "a", "d"], ["", "c", ""], ["", "", ""]]);
    expect(run("down")).toEqual([["", "", ""], ["", "a", ""], ["b", "c", "d"]]);
    expect(run("left")).toEqual([["a", "", ""], ["b", "", ""], ["c", "d", ""]]);
    expect(run("right")).toEqual([["", "", "a"], ["", "", "b"], ["", "c", "d"]]);
  });

  it("compatta: scrive solo ciò che cambia e porta con sé il formato delle date", () => {
    const g: Matrix = [["a"], [""], [""], [45000]];
    const f: Matrix = [["General"], ["General"], ["General"], ["dd/mm/yyyy"]];
    expect(apply(g, compactOrder(g, "up"), {}, g, f).writes).toEqual([{ row: 1, col: 0, value: 45000, numberFormat: "dd/mm/yyyy" }, { row: 3, col: 0, value: "" }]);
  });

  it("il caso non perde e non duplica celle, e le righe restano intere", () => {
    expect(shuffleOrder(5, 4).sort((a, b) => a - b)).toEqual(Array.from({ length: 20 }, (_, i) => i));
    const { out } = apply([[1, "a"], [2, "b"], [3, "c"]], randomLinesOrder(3, 2, "rows", seq(0, 0)));
    expect(out).toEqual([[2, "b"], [3, "c"], [1, "a"]]);
  });
});

describe("contenuti spostati", () => {
  it("testi che sembrano numeri ed errori", () => {
    const values: Matrix = [["007"], ["#N/A"]];
    const plan = planRearrange({ values, formulas: values, errors: [[false], [true]] }, [1, 0], { sheet: "Dati", area: { row: 0, col: 0, rows: 2, cols: 1 }, tables: [], keepFormulas: true, keepFormats: false });
    expect(plan.writes.map((w) => w.value)).toEqual(["#N/A", "'007"]);
  });

  it("copia altrove: tutte le celle, comprese le vuote", () => {
    expect(apply([["a", ""]], [0, 1], { copy: true, keepFormulas: false }).writes).toEqual([{ row: 0, col: 0, value: "a", numberFormat: "General" }, { row: 0, col: 1, value: "" }]);
  });
});

describe("formule spostate", () => {
  const area = { row: 1, col: 0, rows: 3, cols: 3 };
  const f: Matrix = [[1, "=A2*$E$1", "=SUM(A$2:A2)"], [2, "=A3*$E$1", "=SUM(A2:A4)"], [3, "=A4*$E$1", "=C2+SUM(A:A)"]];
  const v: Matrix = [[1, 10, 1], [2, 20, 6], [3, 30, 7]];

  it("seguono i dati quando si specchiano le righe", () => {
    const r = apply(f, mirrorOrder(3, 3, "rows"), { area }, v);
    expect(r.out).toEqual([[3, "=A2*$E$1", "=C4+SUM(A:A)"], [2, "=A3*$E$1", "=SUM(A2:A4)"], [1, "=A4*$E$1", "=SUM(A$4:A4)"]]);
    expect(r.lostFormulas).toBe(0);
  });

  it("seguono i dati quando si specchiano le colonne", () => {
    const r = apply(f, mirrorOrder(3, 3, "columns"), { area }, v);
    expect(r.out[0]).toEqual(["=SUM(C$2:C2)", "=C2*$E$1", 1]);
    // La colonna A intera non può seguire tre celle: resta il valore
    expect(r.out[2]).toEqual([7, "=C4*$E$1", 3]);
    expect(r.lostFormulas).toBe(1);
  });

  it("diventano valori se le celle si sparpagliano o se richiesto", () => {
    const g: Matrix = [["=SUM(B1:B2)", 1], ["", 2], ["", 3]];
    const values: Matrix = [[3, 1], ["", 2], ["", 3]];
    // Ordine delle righe: 1, 3, 2
    expect(apply(g, [0, 1, 4, 5, 2, 3], {}, values)).toMatchObject({ lostFormulas: 1, out: [[3, 1], ["", 3], ["", 2]] });
    expect(apply(g, [0, 1, 2, 3, 4, 5], { keepFormulas: false }, values)).toMatchObject({ lostFormulas: 0, out: values });
    expect(apply([['=INDIRECT("A1")'], [1]], [1, 0], {}, [[5], [1]])).toMatchObject({ lostFormulas: 1, out: [[1], [5]] });
  });

  it("riferimenti ad altri fogli, testi e formule già al loro posto", () => {
    const g: Matrix = [["=Altro!A1&\"A1\"", 1], ["=Dati!B1", 2]];
    expect(apply(g, mirrorOrder(2, 2, "rows"), {}, [["x", 1], [1, 2]]).out).toEqual([["=Dati!B2", 2], ["=Altro!A1&\"A1\"", 1]]);
    // La formula non si sposta, ma la cella a cui punta sì
    expect(apply([["=B1", 1, 2]], [0, 2, 1], {}, [[1, 1, 2]]).out).toEqual([["=C1", 2, 1]]);
  });

  it("riferimenti alle tabelle", () => {
    const tables: SourceTable[] = [{ name: "T", data: { row: 1, col: 0, rows: 2, cols: 2 }, headerRow: 0, columns: ["q", "tot"] }];
    const area2 = { row: 1, col: 0, rows: 2, cols: 2 };
    const g: Matrix = [[1, "=[@q]*2"], [5, "=SUM(T[q])"]];
    const values: Matrix = [[1, 2], [5, 6]];
    expect(apply(g, mirrorOrder(2, 2, "rows"), { area: area2, tables }, values).out).toEqual([[5, "=SUM(T[q])"], [1, "=[@q]*2"]]);
    // Le intestazioni restano ferme: il nome della colonna indicherebbe altri dati
    expect(apply(g, mirrorOrder(2, 2, "columns"), { area: area2, tables }, values).out).toEqual([["=B2*2", 1], ["=SUM(B2:B3)", 5]]);
  });
});
