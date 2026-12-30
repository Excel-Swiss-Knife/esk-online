/**
 * Eliminazione e inserimento di righe e colonne — porting di frmDeleteEmptyHiddenRC,
 * frmDeletePartiallyEmptyRows, frmInsertRows e frmInsertColumns (ESK 26.1.0).
 * "Linea" = riga o colonna: la logica è la stessa, per le colonne si passa la matrice trasposta.
 */
import type { Rect } from "./region";
import { looksEmpty, readCell, type Grid } from "./cells";
import { isEmpty, type Matrix } from "./types";

export function transpose<T>(m: T[][]): T[][] {
  return m.length ? m[0].map((_, c) => m.map((row) => row[c])) : [];
}

/** Griglia con righe e colonne scambiate. */
export function transposeGrid(g: Grid): Grid {
  return {
    values: transpose(g.values),
    formulas: g.formulas && transpose(g.formulas),
    text: g.text && transpose(g.text),
    numberFormats: g.numberFormats && transpose(g.numberFormats),
    errors: g.errors && transpose(g.errors),
    filled: g.filled && transpose(g.filled),
    hidden: g.hidden && ((r, c) => g.hidden!(c, r)),
    decimalSeparator: g.decimalSeparator,
  };
}

/**
 * Segna le righe e le colonne che contengono qualcosa. Si chiama su un pezzo di foglio alla volta.
 * @param nullFormulas considera vuote anche le formule con risultato vuoto
 */
export function markFilled(part: { values: Matrix; formulas: Matrix }, firstRow: number, nullFormulas: boolean, rows: Set<number>, cols: Set<number>): void {
  const m = nullFormulas ? part.values : part.formulas;
  m.forEach((row, r) =>
    row.forEach((v, c) => {
      if (isEmpty(v)) return;
      rows.add(firstRow + r);
      cols.add(c);
    }),
  );
}

/** Linee da eliminare, in ordine. Come in VBA le "prime N" si contano dopo aver tolto quelle vuote e nascoste. */
export function planDeletions(lines: Iterable<number>, first: number): number[] {
  const out = new Set(lines);
  for (let i = 0, left = first; left > 0; i++) {
    if (out.has(i)) continue;
    out.add(i);
    left--;
  }
  return [...out].sort((a, b) => a - b);
}

/** Righe in cui tutte le colonne scelte sono vuote. Con advanced valgono anche spazi, formule vuote e caratteri non stampabili. */
export function partiallyEmptyRows(grid: Grid, o: { columns: number[]; hasHeader: boolean; advanced: boolean }): number[] {
  const out: number[] = [];
  if (!o.columns.length) return out;
  for (let r = o.hasHeader ? 1 : 0; r < grid.values.length; r++) {
    const blank = (c: number) =>
      !grid.errors?.[r]?.[c] && (o.advanced ? looksEmpty(grid.values[r][c]) : isEmpty(grid.formulas?.[r]?.[c] ?? grid.values[r][c]));
    if (o.columns.every(blank)) out.push(r);
  }
  return out;
}

export interface InsertOptions {
  /** Linee di intestazione, da non toccare. */
  header: number;
  /** Ogni N linee, a ogni cambio di valore, oppure dopo ogni linea quante ne indica la colonna scelta. */
  where: "every" | "change" | "count";
  step: number;
  /** Colonna (o riga) con i valori, per "change" e "count". */
  key: number;
  /** Quante linee inserire, per "every" e "change". */
  count: number;
  /** Con "count": una linea in meno del numero indicato. */
  minusOne: boolean;
  extra: "none" | "subtotal" | "fill";
}

/** `count` linee da inserire dopo la linea `after`; il blocco che le precede inizia da `from`. */
export interface Insertion {
  from: number;
  after: number;
  count: number;
}

export function planInsertions(values: Matrix, o: InsertOptions): Insertion[] {
  const out: Insertion[] = [];
  const last = values.length - 1;
  if (o.where === "count") {
    for (let i = o.header; i <= last; i++) {
      const v = values[i][o.key];
      const n = isEmpty(v) || typeof v === "boolean" ? NaN : Math.round(Number(v)) - (o.minusOne ? 1 : 0);
      if (n > 0) out.push({ from: i, after: i, count: n });
    }
    return out;
  }
  for (let from = o.header; from <= last; ) {
    let after = from;
    if (o.where === "every") after = Math.min(from + o.step - 1, last);
    else while (after < last && values[after + 1][o.key] === values[from][o.key]) after++;
    // In fondo ai dati si inserisce solo se c'è qualcosa da scrivere
    const complete = o.where === "change" || after - from + 1 === o.step;
    if (after < last || o.extra === "subtotal" || (o.extra === "fill" && complete)) out.push({ from, after, count: o.count });
    from = after + 1;
  }
  return out;
}

/** Colonne (o righe) da sommare nei subtotali: contengono numeri e non date. La prima ospita l'etichetta. */
export function subtotalLines(grid: Grid, o: Pick<InsertOptions, "header" | "where" | "key">): number[] {
  const out: number[] = [];
  const n = grid.values[0]?.length ?? 0;
  for (let c = 1; c < n; c++) {
    if (o.where === "change" && c === o.key) continue;
    let numbers = false;
    let dates = false;
    for (let r = o.header; r < grid.values.length; r++) {
      if (typeof grid.values[r][c] !== "number") continue;
      if (readCell(grid, r, c).isDate) dates = true;
      else numbers = true;
    }
    if (numbers && !dates) out.push(c);
  }
  return out;
}

/** Totale delle linee da inserire, per controllare che stiano nel foglio. */
export function totalInserted(plan: Insertion[]): number {
  return plan.reduce((n, x) => n + x.count, 0);
}

/** Dove si trova un rettangolo dopo aver eliminato dal foglio righe e colonne intere. */
export function rectAfterDeletion(rect: Rect, gone: { rows: number[]; cols: number[] }): Rect {
  const before = (list: number[], start: number) => list.filter((i) => i < start).length;
  const inside = (list: number[], start: number, count: number) => list.filter((i) => i >= start && i < start + count).length;
  return {
    row: rect.row - before(gone.rows, rect.row),
    col: rect.col - before(gone.cols, rect.col),
    rows: rect.rows - inside(gone.rows, rect.row, rect.rows),
    cols: rect.cols - inside(gone.cols, rect.col, rect.cols),
  };
}
