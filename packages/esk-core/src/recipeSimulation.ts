/**
 * Calcolo in memoria di una Ricetta: applica i passaggi a una copia dei dati con la stessa logica
 * dell'esecuzione. Serve per l'anteprima e per accorgersi prima di scrivere se una colonna manca.
 * Excel non ricalcola nulla: le formule che dipendono da celle modificate tengono il valore attuale.
 */
import { columnLetter } from "./address";
import { planCells, readCell, valueToText, type Grid } from "./cells";
import { findDuplicateRows, planHighlight, rowsToProcess } from "./duplicates";
import { planEmptyCells, planFill, type EmptyCellsOptions, type FillOptions } from "./fill";
import type { IfErrorOptions, ReplaceResultOptions } from "./formulaTools";
import { joinTooLong, joinWrites, planJoin, type JoinOptions } from "./join";
import { partiallyEmptyRows, planDeletions } from "./lines";
import { PREVIEW_COLS, PREVIEW_ROWS, compactParts, shownText, type PreviewCell, type PreviewTable } from "./preview";
import {
  columnRef,
  columnText,
  findColumn,
  headerTexts,
  isCellRecipeTool,
  recipeTransform,
  stepObstacle,
  type ColumnAliases,
  type ColumnRef,
  type Recipe,
  type RecipeStep,
  type StepObstacle,
} from "./recipes";
import { planSplit, planSplitWrites, type SplitOptions } from "./splitColumn";
import { planTrim, trimText, type TrimOptions } from "./trim";
import type { CellValue, CellWrite } from "./types";

/** La tabella da elaborare, con ciò che serve sapere del resto del foglio. */
export interface RecipeInput {
  grid: Grid;
  /** Posizione della tabella nel foglio. */
  row: number;
  col: number;
  /** L'intervallo è l'intero foglio: le righe vuote si cercano anche sopra. */
  wholeSheet: boolean;
  /** Righe e colonne della tabella (da 0) che hanno dati anche fuori: non sono mai vuote. */
  busyRows?: ReadonlySet<number>;
  busyCols?: ReadonlySet<number>;
  /** Righe del foglio sopra la tabella che contengono dati. */
  filledAbove?: ReadonlySet<number>;
  /** Colonne del foglio a sinistra della tabella che contengono dati. */
  filledLeft?: ReadonlySet<number>;
  /** Mancano le ultime righe: non si può dire se una colonna è vuota. */
  partial?: boolean;
}

export type RecipeProblem = { step: number } & (
  | { kind: "missing"; ref: ColumnRef; headers: string[] }
  | { kind: "obstacle"; obstacle: StepObstacle }
  | { kind: "tooLong" | "fewColumns" | "empty" | "invalid" }
);

export interface RecipeSimulation {
  table: PreviewTable;
  changed: number;
  removedRows: number;
  removedCols: number;
  addedCols: number;
  highlighted: number;
  /** Formule sostituite dal loro valore. */
  lostFormulas: number;
  /** Restano formule il cui risultato potrebbe cambiare. */
  formulas: boolean;
  /** Celle o righe interessate da ogni passaggio; null se è disattivato. */
  counts: Array<number | null>;
  problem?: RecipeProblem;
}

interface SimCell {
  value: CellValue;
  formula?: string;
  text: string;
  format: CellValue;
  error: boolean;
  filled: boolean;
  fill?: string;
}

interface Line {
  /** Indice nella tabella di partenza; -1 per una colonna inserita. */
  from: number;
  hidden: boolean;
}

const EMPTY = (): SimCell => ({ value: "", text: "", format: "General", error: false, filled: false });
const cellAt = (g: Grid, r: number, c: number): SimCell => ({
  value: g.values[r][c],
  formula: readCell(g, r, c).formula,
  text: shownText(g, r, c),
  format: g.numberFormats?.[r]?.[c] ?? "General",
  error: !!g.errors?.[r]?.[c],
  filled: g.filled?.[r]?.[c] ?? g.values[r][c] !== "",
});

const escape = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/** Come Excel legge un testo scritto in una cella. Date e simili restano testo: per l'anteprima non cambia nulla. */
export function typedValue(v: CellValue, format: CellValue, dec: string): CellValue {
  if (typeof v !== "string") return v;
  if (v.startsWith("'")) return v.slice(1);
  if (format === "@") return v;
  const [d, th] = [escape(dec), escape(dec === "," ? "." : ",")];
  const s = v.trim();
  if (new RegExp(`^[-+]?(\\d+|\\d{1,3}(${th}\\d{3})+)(${d}\\d*)?$`).test(s)) {
    return Number(s.replaceAll(dec === "," ? "." : ",", "").replace(dec, "."));
  }
  return v;
}

class Sim {
  readonly dec: string;
  /** Ogni riga e colonna mai esistita, nell'ordine del foglio: quelle tolte restano per mostrarle barrate. */
  allCols: Line[];
  rows: Line[];
  cols: Line[];
  cells = new Map<Line, Map<Line, SimCell>>();
  row: number;
  col: number;
  filledAbove: Set<number>;
  filledLeft: Set<number>;
  lostFormulas = 0;

  constructor(readonly input: RecipeInput) {
    const g = input.grid;
    this.dec = g.decimalSeparator ?? ",";
    const width = g.values[0]?.length ?? 0;
    const hiddenRow = (r: number) => !!g.hidden && g.values[r].every((_, c) => g.hidden!(r, c));
    const hiddenCol = (c: number) => !!g.hidden && g.values.every((_, r) => g.hidden!(r, c));
    this.rows = g.values.map((_, r) => ({ from: r, hidden: hiddenRow(r) }));
    this.cols = Array.from({ length: width }, (_, c) => ({ from: c, hidden: hiddenCol(c) }));
    // Tutto nascosto da un solo verso: basta quello
    if (this.rows.length && this.rows.every((x) => x.hidden)) this.cols.forEach((x) => (x.hidden = false));
    this.allCols = [...this.cols];
    this.rows.forEach((r) => this.cells.set(r, new Map(this.cols.map((c) => [c, cellAt(g, r.from, c.from)]))));
    this.row = input.row;
    this.col = input.col;
    this.filledAbove = new Set(input.filledAbove);
    this.filledLeft = new Set(input.filledLeft);
  }

  at(r: number, c: number): SimCell {
    return this.cells.get(this.rows[r])!.get(this.cols[c])!;
  }

  headers(recipe: Recipe): string[] | null {
    return recipe.hasHeader && this.rows.length ? headerTexts(this.cols.map((_, c) => this.at(0, c).value)) : null;
  }

  /** Parte della tabella nella forma usata dagli strumenti. */
  grid(firstRow: number, cols: number[], skipHidden: boolean): Grid {
    const rows = this.rows.slice(firstRow).map((_, r) => cols.map((c) => this.at(r + firstRow, c)));
    const map = <T>(f: (x: SimCell) => T) => rows.map((row) => row.map(f));
    return {
      values: map((x) => x.value),
      formulas: map((x) => x.formula ?? x.value),
      text: map((x) => x.text),
      numberFormats: map((x) => x.format),
      errors: map((x) => x.error),
      filled: map((x) => x.filled),
      hidden: skipHidden ? (r, c) => this.rows[r + firstRow].hidden || this.cols[cols[c]].hidden : undefined,
      decimalSeparator: this.dec,
    };
  }

  /** @param result valore di una formula scritta, se si può prevedere */
  write(writes: CellWrite[], firstRow: number, cols: number[], result?: (cell: SimCell, w: CellWrite) => CellValue | undefined): void {
    for (const w of writes) {
      const cell = this.at(w.row + firstRow, cols[w.col]);
      if (w.numberFormat !== undefined) cell.format = w.numberFormat;
      if (w.formula !== undefined) {
        const value = result?.(cell, w);
        cell.formula = w.formula;
        if (value !== undefined) this.set(cell, value);
      } else if (w.value !== undefined) {
        if (cell.formula) this.lostFormulas++;
        cell.formula = undefined;
        this.set(cell, typedValue(w.value, cell.format, this.dec));
      }
    }
  }

  private set(cell: SimCell, value: CellValue): void {
    cell.value = value;
    cell.text = valueToText(value, this.dec);
    cell.error = false;
    cell.filled = value !== "";
  }

  removeRows(rows: number[]): void {
    const gone = new Set(rows);
    this.rows = this.rows.filter((_, r) => !gone.has(r));
  }

  removeCols(cols: number[]): void {
    const gone = new Set(cols);
    this.cols = this.cols.filter((_, c) => !gone.has(c));
  }

  insertCols(after: number, count: number): void {
    const added = Array.from({ length: count }, (): Line => ({ from: -1, hidden: false }));
    this.allCols.splice(this.allCols.indexOf(this.cols[after]) + 1, 0, ...added);
    this.cols.splice(after + 1, 0, ...added);
    this.cells.forEach((row) => added.forEach((c) => row.set(c, EMPTY())));
  }
}

const isProblem = (x: number | Omit<RecipeProblem, "step">): x is Omit<RecipeProblem, "step"> => typeof x !== "number";

function runStep(sim: Sim, recipe: Recipe, step: RecipeStep, aliases: ColumnAliases): number | Omit<RecipeProblem, "step"> {
  const obstacle = stepObstacle(step.tool, step.options, !!step.columns);
  if (obstacle) return { kind: "obstacle", obstacle } as Omit<RecipeProblem, "step">;
  const headers = sim.headers(recipe);
  const missing: ColumnRef[] = [];
  const find = (refs: ColumnRef[] | undefined) =>
    refs
      ? [
          ...new Set(
            refs.map((ref) => {
              const i = findColumn(ref, headers, sim.cols.length, aliases);
              if (i < 0) missing.push(ref);
              return i;
            }),
          ),
        ]
      : sim.cols.map((_, i) => i);
  const cols = find(step.columns);
  const keys = find(step.keys);
  if (missing.length) {
    const shown = sim.cols.map((_, i) => columnText(columnRef(headers, i)));
    return { kind: "missing", ref: missing[0], headers: shown } as Omit<RecipeProblem, "step">;
  }

  const first = recipe.hasHeader && step.skipHeader ? 1 : 0;
  if (sim.rows.length <= first) return 0;
  const o = step.options;
  const skipHidden = !!o.ignoreHidden;

  if (isCellRecipeTool(step.tool)) {
    const grid = sim.grid(first, cols, skipHidden);
    const transform = recipeTransform(step.tool, o);
    const writes = planCells(grid, transform, step.tool === "ifError");
    sim.write(writes, first, cols, (cell, w) => {
      if (step.tool === "ifError") return cell.error ? typedValue((o as unknown as IfErrorOptions).value, "General", sim.dec) : undefined;
      if (step.tool === "replaceResult") {
        const x = o as unknown as ReplaceResultOptions;
        const same = !cell.error && typedValue(x.result.trim(), "General", sim.dec) === cell.value;
        return same ? typedValue(x.value, "General", sim.dec) : undefined;
      }
      // Il risultato della nuova formula è quello che lo strumento darebbe su un valore
      const res = transform({ ...readCell(grid, w.row, w.col), formula: undefined });
      if (res === undefined || typeof res === "string") return res;
      return "number" in res ? res.number : "text" in res ? res.text : undefined;
    });
    return writes.length;
  }

  switch (step.tool) {
    case "trim": {
      const x = o as unknown as TrimOptions;
      const grid = sim.grid(first, cols, skipHidden);
      const writes = planTrim(grid.values, grid.formulas!, x, grid.hidden);
      sim.write(writes, first, cols, (cell) => trimText(String(cell.value), x));
      return writes.length;
    }
    case "fill": {
      const writes = planFill(sim.grid(first, cols, true), o as unknown as FillOptions);
      sim.write(writes, first, cols);
      return writes.length;
    }
    case "emptyCells": {
      const grid = sim.grid(first, cols, false);
      const plan = planEmptyCells(grid, o as unknown as EmptyCellsOptions, (r, c) => grid.filled![r][c]);
      sim.write(plan.writes, first, cols);
      return plan.count;
    }
    case "split": {
      if (cols.length !== 1) return { kind: "invalid" };
      const x = o as unknown as SplitOptions;
      const col = cols[0];
      const grid = sim.grid(first, cols, false);
      const plan = planSplit(grid.values, x, grid.errors!.map((r) => r[0]));
      if (plan.extraCols) sim.insertCols(col, plan.extraCols);
      const last = col + plan.targetColOffset + plan.tokensMax - 1;
      if (last >= sim.cols.length) sim.insertCols(sim.cols.length - 1, last - sim.cols.length + 1);
      const dest = Array.from({ length: plan.tokensMax }, (_, i) => col + plan.targetColOffset + i);
      const existing = x.insertCols || x.overwrite ? undefined : sim.grid(first, dest, false).values;
      sim.rows.slice(first).forEach((_, r) => dest.forEach((c) => (sim.at(r + first, c).format = "@")));
      sim.write(planSplitWrites(plan, x, existing), first, dest);
      return plan.tokens.length;
    }
    case "joinColumns": {
      if (cols.length < 2) return { kind: "fewColumns" };
      const plan = planJoin(sim.grid(first, cols, skipHidden), { ...(o as unknown as JoinOptions), axis: "columns", inPlace: true });
      if (joinTooLong(plan)) return { kind: "tooLong" };
      sim.write(plan.clear, first, cols);
      sim.write(joinWrites(plan, "columns"), first, cols);
      sim.removeCols(plan.remove.map((i) => cols[i]));
      return plan.results.length;
    }
    case "duplicates": {
      const x = o as { hasHeader: boolean; action: string; keepFirst: boolean; differentColors: boolean; color: string; useMinDupes: boolean; minDupes: number };
      const grid = sim.grid(first, cols, false);
      const result = findDuplicateRows(grid.values, { columns: keys, hasHeader: x.hasHeader, minDupes: x.useMinDupes ? Math.max(1, x.minDupes) : 0 });
      if (x.action === "highlight") {
        const plan = planHighlight(result, x);
        sim.rows.slice(first).forEach((_, r) => cols.forEach((c) => (sim.at(r + first, c).fill = undefined)));
        plan.forEach((h) => cols.forEach((c) => (sim.at(h.row + first, c).fill = h.color)));
        return plan.length;
      }
      const rows = rowsToProcess(result, x.keepFirst);
      if (x.action === "delete") sim.removeRows(rows.map((r) => r + first));
      else sim.write(rows.flatMap((row) => cols.map((_, col) => ({ row, col, value: "" }))), first, cols);
      return rows.length;
    }
    case "deletePartial": {
      const x = o as { hasHeader: boolean; advanced: boolean };
      const rows = partiallyEmptyRows(sim.grid(first, sim.cols.map((_, i) => i), false), { ...x, columns: keys });
      sim.removeRows(rows.map((r) => r + first));
      return rows.length;
    }
    case "deleteLines":
      return deleteLines(sim, first, o);
  }
  return { kind: "invalid" };
}

/** Righe e colonne vuote o prime N, contate nel foglio come fa lo strumento. */
function deleteLines(sim: Sim, first: number, o: Record<string, unknown>): number {
  const { input } = sim;
  const blank = (x: SimCell) => (o.nullFormulas ? x.value === "" : x.value === "" && !x.formula);
  const lines = (which: "rows" | "cols"): number[] => {
    const byRow = which === "rows";
    const [own, start, filled, busy] = byRow
      ? [sim.rows, sim.row, sim.filledAbove, input.busyRows]
      : [sim.cols, sim.col, sim.filledLeft, input.busyCols];
    const empty: number[] = [];
    if (byRow ? o.emptyRows : o.emptyCols && !input.partial) {
      if (input.wholeSheet) for (let i = 0; i < start; i++) if (!filled.has(i)) empty.push(i);
      own.forEach((line, i) => {
        if (byRow && i < first) return;
        const cells = byRow ? sim.cols.map((_, c) => sim.at(i, c)) : sim.rows.map((_, r) => sim.at(r, i));
        if (!busy?.has(line.from) && cells.every(blank)) empty.push(start + i);
      });
    }
    const wanted = byRow ? (o.useFirstRows ? Number(o.firstRows) : 0) : o.useFirstCols ? Number(o.firstCols) : 0;
    return planDeletions(empty, wanted);
  };
  // Lo strumento decide righe e colonne prima di eliminare
  const rows = lines("rows");
  const cols = lines("cols");
  const shift = (filled: Set<number>, gone: number[]) => new Set([...filled].filter((i) => !gone.includes(i)).map((i) => i - gone.filter((g) => g < i).length));
  sim.removeRows(rows.map((r) => r - sim.row));
  sim.removeCols(cols.map((c) => c - sim.col));
  sim.filledAbove = shift(sim.filledAbove, rows);
  sim.filledLeft = shift(sim.filledLeft, cols);
  sim.row -= rows.filter((r) => r < sim.row).length;
  sim.col -= cols.filter((c) => c < sim.col).length;
  return rows.length + cols.length;
}

/** Applica la Ricetta in memoria. Si ferma al primo passaggio che non può funzionare. */
export function simulateRecipe(input: RecipeInput, recipe: Recipe, aliases: ColumnAliases = {}): RecipeSimulation {
  const sim = new Sim(input);
  const counts: Array<number | null> = [];
  let problem: RecipeProblem | undefined;
  for (const [i, step] of recipe.steps.entries()) {
    if (step.off) {
      counts.push(null);
      continue;
    }
    let result: ReturnType<typeof runStep>;
    try {
      result = sim.rows.length && sim.cols.length ? runStep(sim, recipe, step, aliases) : { kind: "empty" };
    } catch {
      // Opzioni di un file modificato a mano
      result = { kind: "invalid" };
    }
    if (isProblem(result)) {
      problem = { step: i, ...result } as RecipeProblem;
      break;
    }
    counts.push(result);
  }
  return { ...compare(sim, recipe), counts, ...(problem ? { problem } : {}) };
}

/** Differenze tra la tabella di partenza e il risultato. */
function compare(sim: Sim, recipe: Recipe): Omit<RecipeSimulation, "counts" | "problem"> {
  const { grid, row, col } = sim.input;
  const keptRows = new Set(sim.rows);
  const keptCols = new Set(sim.cols);
  const header = recipe.hasHeader ? sim.rows[0] : undefined;
  const allRows = [...sim.cells.keys()];
  // Una colonna inserita e poi tolta non è mai esistita
  const allCols = sim.allCols.filter((c) => c.from >= 0 || keptCols.has(c));

  const differs = (r: Line, c: Line): boolean => {
    const now = sim.cells.get(r)!.get(c)!;
    if (c.from < 0) return now.value !== "" || !!now.formula;
    return now.value !== grid.values[r.from][c.from] || (now.formula ?? "") !== (readCell(grid, r.from, c.from).formula ?? "");
  };
  let changed = 0;
  let highlighted = 0;
  let formulas = false;
  const important: Line[] = [];
  for (const r of allRows) {
    if (!keptRows.has(r)) {
      important.push(r);
      continue;
    }
    let touched = false;
    let filled = false;
    for (const c of sim.cols) {
      const x = sim.cells.get(r)!.get(c)!;
      if (x.formula) formulas = true;
      if (x.fill) filled = true;
      if (differs(r, c)) {
        changed++;
        touched = true;
      }
    }
    if (filled) highlighted++;
    if ((touched || filled) && r !== header) important.push(r);
  }

  const wanted = new Set(important.slice(0, PREVIEW_ROWS));
  for (const r of allRows) {
    if (wanted.size >= Math.min(10, PREVIEW_ROWS)) break;
    if (r !== header) wanted.add(r);
  }
  const rows = allRows.filter((r) => wanted.has(r));
  const matters = (c: Line) => c.from < 0 || !keptCols.has(c) || rows.some((r) => keptRows.has(r) && differs(r, c));
  const chosen = new Set([...allCols.filter(matters), ...allCols].slice(0, allCols.length > PREVIEW_COLS ? PREVIEW_COLS : undefined));
  const cols = allCols.length > PREVIEW_COLS ? allCols.filter((c) => chosen.has(c) && [...chosen].indexOf(c) < PREVIEW_COLS) : allCols;

  const table: PreviewTable = {
    columns: cols.map((c) => {
      const title = header ? sim.cells.get(header)!.get(c)!.text : "";
      return {
        label: title || (c.from < 0 ? "" : columnLetter(col + c.from)),
        ...(c.from < 0 ? { kind: "new" as const } : {}),
        ...(keptCols.has(c) ? {} : { removed: true }),
      };
    }),
    rows: rows.map((r, i) => {
      const removed = !keptRows.has(r);
      return {
        label: String(row + r.from + 1),
        ...(i > 0 && rows[i - 1].from !== r.from - 1 ? { groupStart: true } : {}),
        ...(removed ? { removed } : {}),
        cells: cols.map((c): PreviewCell => {
          const gone = removed || !keptCols.has(c);
          const now = sim.cells.get(r)!.get(c)!;
          const text = gone ? (c.from < 0 ? "" : shownText(grid, r.from, c.from)) : now.text;
          return {
            parts: compactParts([{ text }]),
            ...(now.fill && !gone ? { fill: now.fill } : {}),
            ...(gone ? (removed ? {} : { state: "gone" as const }) : differs(r, c) ? { state: "new" as const } : {}),
          };
        }),
      };
    }),
    more: Math.max(0, important.length - PREVIEW_ROWS),
  };
  return {
    table,
    changed,
    removedRows: allRows.length - sim.rows.length,
    removedCols: sim.allCols.filter((c) => c.from >= 0 && !keptCols.has(c)).length,
    addedCols: sim.cols.filter((c) => c.from < 0).length,
    highlighted,
    lostFormulas: sim.lostFormulas,
    formulas,
  };
}

/** Le colonne di un elenco crescente riunite in blocchi vicini [inizio, quantità]. */
export function columnBlocks(cols: number[]): Array<[start: number, count: number]> {
  const out: Array<[number, number]> = [];
  for (const c of [...cols].sort((a, b) => a - b)) {
    const last = out[out.length - 1];
    if (last && last[0] + last[1] === c) last[1]++;
    else out.push([c, 1]);
  }
  return out;
}
