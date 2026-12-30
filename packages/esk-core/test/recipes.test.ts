import { describe, expect, it } from "vitest";
import {
  columnRef,
  columnText,
  findColumn,
  freeName,
  parseColumns,
  parseRecipes,
  recipeTransform,
  serializeRecipes,
  simulateRecipe,
  stepObstacle,
  typedValue,
  type CellValue,
  type Grid,
  type Recipe,
  type RecipeInput,
  type RecipeStep,
} from "../src";

const grid = (rows: CellValue[][], more: Partial<Grid> = {}): Grid => ({ values: rows, formulas: rows, ...more });
const input = (rows: CellValue[][], more: Partial<RecipeInput> = {}): RecipeInput => ({ grid: grid(rows), row: 0, col: 0, wholeSheet: false, ...more });
const recipe = (steps: RecipeStep[], more: Partial<Recipe> = {}): Recipe => ({ id: "1", name: "Prova", hasHeader: true, wholeSheet: false, steps, ...more });
const shown = (s: ReturnType<typeof simulateRecipe>) => s.table.rows.map((r) => (r.removed ? "-" : "") + r.cells.map((c) => c.parts.map((p) => p.text).join("")).join("|"));

const TRIM: RecipeStep = { tool: "trim", options: { mode: "all" } };
const proper = (...names: string[]): RecipeStep => ({ tool: "case", options: { mode: "proper" }, columns: names.map((name) => ({ name })) });
const NUMBERS: RecipeStep = { tool: "toNumbers", options: { direction: "toNumber", decimal: ",", thousands: "." }, columns: [{ name: "Importo" }] };
const DUPES: RecipeStep = {
  tool: "duplicates",
  options: { hasHeader: true, action: "delete", keepFirst: true, differentColors: false, color: "#FFFF00", useMinDupes: false, minDupes: 1 },
  keys: [{ name: "Email" }],
};
const EMPTY_ROWS: RecipeStep = { tool: "deleteLines", options: { emptyRows: true, emptyCols: false, nullFormulas: false, hiddenRows: false, hiddenCols: false } };

const FEB: CellValue[][] = [
  ["Email", "Cliente", "Importo", "Città"],
  ["p@x.it", "GALLO  paola", "'420,00".slice(1), " torino"],
  ["m@x.it", " riva marco", "1.015,30", "COMO"],
  ["", "", "", ""],
  ["p@x.it", "Gallo Paola", "420,00", "Torino"],
];

describe("colonne di una ricetta", () => {
  const headers = ["Email", "Importo", "", "importo "];
  it("ricorda il nome, o la posizione se manca", () => {
    expect(columnRef(headers, 1)).toEqual({ name: "Importo" });
    expect(columnRef(headers, 3)).toEqual({ name: "importo", nth: 1 });
    expect(columnRef(headers, 2)).toEqual({ position: 2 });
    expect(columnRef(null, 1)).toEqual({ position: 1 });
  });
  it("trova la colonna senza badare a maiuscole e spazi", () => {
    expect(findColumn({ name: " IMPORTO" }, headers, 4)).toBe(1);
    expect(findColumn({ name: "Importo", nth: 1 }, headers, 4)).toBe(3);
    expect(findColumn({ position: 9 }, headers, 4)).toBe(-1);
    expect(findColumn({ name: "Posta" }, headers, 4)).toBe(-1);
    expect(findColumn({ name: "Posta" }, headers, 4, { "posta|0": "Email" })).toBe(0);
    expect(findColumn({ name: "constructor" }, headers, 4)).toBe(-1);
  });
  it("si scrive e si rilegge", () => {
    const refs = [{ name: "Importo", nth: 1 }, { position: 2 }, { name: "Città" }];
    expect(refs.map(columnText).join("; ")).toBe("Importo [2]; #3; Città");
    expect(parseColumns("Importo [2]; #3; Città;")).toEqual(refs);
  });
});

describe("simulateRecipe", () => {
  it("ritrova le colonne in un altro ordine e applica tutti i passaggi", () => {
    const s = simulateRecipe(input(FEB), recipe([EMPTY_ROWS, TRIM, proper("Cliente", "Città"), NUMBERS, DUPES]));
    expect(s.problem).toBeUndefined();
    expect(s.removedRows).toBe(2);
    expect(shown(s)).toEqual(["p@x.it|Gallo Paola|420|Torino", "m@x.it|Riva Marco|1015,3|Como", "-|||", "-p@x.it|Gallo Paola|420,00|Torino"]);
    expect(s.counts).toEqual([1, 3, 4, 3, 1]);
    expect(s.table.columns.map((c) => c.label)).toEqual(FEB[0]);
  });
  it("si ferma prima di iniziare se manca una colonna, e accetta la sostituta", () => {
    const r = recipe([TRIM, { ...DUPES, keys: [{ name: "Posta" }] }]);
    const s = simulateRecipe(input(FEB), r);
    expect(s.problem).toEqual({ step: 1, kind: "missing", ref: { name: "Posta" }, headers: FEB[0] });
    expect(simulateRecipe(input(FEB), r, { "posta|0": "Email" }).problem).toBeUndefined();
  });
  it("salta i passaggi disattivati", () => {
    const s = simulateRecipe(input(FEB), recipe([{ ...proper("Inesistente"), off: true }, TRIM]));
    expect(s.counts).toEqual([null, 3]);
  });
  it("lascia stare l'intestazione se richiesto", () => {
    const rows = [["nome"], ["anna"]];
    const step = proper("nome");
    expect(simulateRecipe(input(rows), recipe([step])).table.columns[0].label).toBe("Nome");
    expect(simulateRecipe(input(rows), recipe([{ ...step, skipHeader: true }])).table.columns[0].label).toBe("nome");
  });
  it("divide una colonna e le successive si trovano ancora", () => {
    const split: RecipeStep = { tool: "split", options: { delimiters: ["{sp}"], deleteDelims: true, keepOriginal: false, insertCols: true, overwrite: false }, columns: [{ name: "Nome" }] };
    const s = simulateRecipe(input([["Nome", "Città"], ["Anna Rossi", "roma"]]), recipe([split, proper("Città")]));
    expect(shown(s)).toEqual(["Anna|Rossi|Roma"]);
    expect(s.addedCols).toBe(1);
    expect(s.table.columns[1]).toEqual({ label: "", kind: "new" });
  });
  it("concatena nell'ordine registrato anche se le colonne sono lontane", () => {
    const join: RecipeStep = { tool: "joinColumns", options: { delimiter: " ", ignoreEmpty: true, originals: "delete", inPlace: true }, columns: [{ name: "Nome" }, { name: "Cognome" }] };
    const s = simulateRecipe(input([["Cognome", "Età", "Nome"], ["Rossi", 30, "Anna"]]), recipe([{ ...join, skipHeader: true }]));
    expect(shown(s)).toEqual(["Rossi|30|Anna Rossi"]);
    expect(s.table.columns.map((c) => !!c.removed)).toEqual([true, false, false]);
    expect(s.removedCols).toBe(1);
  });
  it("una riga vuota nella tabella resta se fuori ha dei dati", () => {
    expect(simulateRecipe(input(FEB, { busyRows: new Set([3]) }), recipe([EMPTY_ROWS])).removedRows).toBe(0);
  });
  it("le prime righe si contano nel foglio e l'intestazione diventa quella dopo", () => {
    const first: RecipeStep = { tool: "deleteLines", options: { useFirstRows: true, firstRows: 2 } };
    const rows = [["Elenco", ""], ["", ""], ["Nome", "Città"], ["anna", "roma"]];
    const s = simulateRecipe(input(rows, { wholeSheet: true }), recipe([first, proper("Nome")]));
    expect(s.problem).toBeUndefined();
    expect(shown(s)).toEqual(["-Elenco|", "-|", "Anna|roma"]);
    // Con la tabella più in basso spariscono righe sopra di lei
    const below = simulateRecipe(input(rows.slice(2), { row: 2 }), recipe([first, proper("Nome")]));
    expect(below.removedRows).toBe(0);
    expect(shown(below)).toEqual(["Anna|roma"]);
  });
  it("prevede il risultato delle formule riscritte e segnala quelle rimaste", () => {
    const g: Grid = { values: [["A"], [" x "], ["#DIV/0!"]], formulas: [["A"], ["=B1"], ["=1/0"]], errors: [[false], [false], [true]] };
    const steps: RecipeStep[] = [{ tool: "trim", options: { mode: "all", keepFormulas: true } }, { tool: "ifError", options: { value: "0" } }];
    const s = simulateRecipe({ ...input([]), grid: g }, recipe(steps));
    expect(shown(s)).toEqual(["x", "0"]);
    expect(s.formulas).toBe(true);
    expect(simulateRecipe({ ...input([]), grid: g }, recipe([TRIM])).lostFormulas).toBe(1);
  });
  it("salta le celle nascoste solo se il passaggio lo chiede", () => {
    const g = { ...grid([["A"], [" x "], [" y "]]), hidden: (r: number) => r === 1 };
    const step = { ...TRIM, options: { ...TRIM.options, ignoreHidden: true } };
    expect(simulateRecipe({ ...input([]), grid: g }, recipe([step])).changed).toBe(1);
    expect(simulateRecipe({ ...input([]), grid: g }, recipe([TRIM])).changed).toBe(2);
  });
  it("colora le righe duplicate", () => {
    const s = simulateRecipe(input(FEB), recipe([{ ...DUPES, options: { ...DUPES.options, action: "highlight" } }]));
    expect(s.highlighted).toBe(2);
    expect(s.changed).toBe(0);
    expect(s.table.rows[0].cells[0].fill).toBe("#FFFF00");
  });
  it("opzioni non valide non fermano il programma", () => {
    expect(simulateRecipe(input(FEB), recipe([{ tool: "recode", options: {} }])).problem).toMatchObject({ kind: "invalid" });
  });
  it("mostra al massimo 12 colonne", () => {
    const wide = [Array.from({ length: 30 }, (_, i) => `C${i}`), Array.from({ length: 30 }, (_, i) => (i === 25 ? " x" : "y"))];
    const s = simulateRecipe(input(wide), recipe([TRIM]));
    expect(s.table.columns).toHaveLength(12);
    expect(s.table.columns.at(-1)!.label).toBe("C25");
  });
});

describe("file delle ricette", () => {
  it("si rilegge uguale, senza id", () => {
    const r = recipe([TRIM, { ...DUPES, off: true }, { ...proper("Città"), skipHeader: true }]);
    const { id: _, ...rest } = r;
    expect(parseRecipes(serializeRecipes([r]))).toEqual({ ok: true, recipes: [rest] });
  });
  it("rifiuta gli altri file", () => {
    for (const x of ["", "{}", "[]", '{"type":"esk-routines","version":1,"recipes":[]}', '{"type":"esk-routines","version":1,"recipes":[{"name":"a","steps":[{"tool":"sortSheets","options":{}}]}]}'])
      expect(parseRecipes(x)).toEqual({ ok: false, reason: "invalid" });
    expect(parseRecipes('{"type":"esk-routines","version":2,"recipes":[]}')).toEqual({ ok: false, reason: "newer" });
  });
});

describe("altro", () => {
  it("dice quali strumenti non diventano un passaggio", () => {
    expect(stepObstacle("sortSheets", {}, false)).toBe("tool");
    expect(stepObstacle("deleteLines", { hiddenRows: true }, false)).toBe("hidden");
    expect(stepObstacle("joinColumns", { inPlace: false }, true)).toBe("destination");
    expect(stepObstacle("duplicates", { action: "delete" }, true)).toBe("partialTable");
    expect(stepObstacle("trim", {}, true)).toBeUndefined();
  });
  it("interpreta i testi come Excel", () => {
    expect(typedValue("'007", "General", ",")).toBe("007");
    expect(typedValue("1.250,50", "General", ",")).toBe(1250.5);
    expect(typedValue("1.25", "General", ",")).toBe("1.25");
    expect(typedValue("12", "@", ",")).toBe("12");
  });
  it("trova un nome libero", () => expect(freeName("Pulizia", ["pulizia", "Pulizia (2)"])).toBe("Pulizia (3)"));
  it("le voci del clic destro non toccano le formule", () => {
    const f = recipeTransform("toNumbers", { direction: "toNumber", decimal: ",", thousands: ".", constantsOnly: true });
    const cell = { value: "1", text: "1", isNumber: false, isDate: false, isPercent: false, isEmpty: false };
    expect(f(cell)).toBeDefined();
    expect(f({ ...cell, formula: "=A1" })).toBeUndefined();
  });
});
