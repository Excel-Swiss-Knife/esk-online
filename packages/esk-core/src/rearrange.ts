/**
 * Strumenti che spostano le celle dentro un intervallo: Compatta, Specchia, Mescola, Ordina in modo casuale.
 *
 * Ognuno calcola solo l'ordine: `from[arrivo] = partenza`, con le celle numerate per righe. Tutte le celle
 * compaiono una volta sola, quindi nessun contenuto va perso. Le formule seguono i dati: un riferimento a una
 * cella spostata punta alla sua nuova posizione, così il risultato non cambia.
 */
import { literal, readCell, type Grid } from "./cells";
import { relocateFormula, type SourceTable } from "./moveFormula";
import { intersect, type Rect } from "./region";
import type { CellWrite, Matrix } from "./types";

export type LineAxis = "rows" | "columns";
export type PushDirection = "up" | "down" | "left" | "right";

const range = (n: number) => Array.from({ length: n }, (_, i) => i);

/** Ordine casuale in cui ogni disposizione è ugualmente probabile (in VBA alcune erano favorite). */
export function shuffled<T>(items: T[], rnd: () => number = Math.random): T[] {
  const a = [...items];
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(rnd() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

export function shuffleOrder(rows: number, cols: number, rnd?: () => number): number[] {
  return shuffled(range(rows * cols), rnd);
}

/** Dall'ordine delle righe (o delle colonne) a quello delle celle. */
function lineOrder(lines: number[], rows: number, cols: number, axis: LineAxis): number[] {
  return range(rows * cols).map((i) => {
    const r = Math.floor(i / cols);
    const c = i % cols;
    return axis === "rows" ? lines[r] * cols + c : r * cols + lines[c];
  });
}

export function randomLinesOrder(rows: number, cols: number, axis: LineAxis, rnd?: () => number): number[] {
  return lineOrder(shuffled(range(axis === "rows" ? rows : cols), rnd), rows, cols, axis);
}

/** Inverte l'ordine delle righe o delle colonne, a gruppi di `group` che restano nel loro verso. */
export function mirrorOrder(rows: number, cols: number, axis: LineAxis, group = 1): number[] {
  const n = axis === "rows" ? rows : cols;
  const lines = range(n).map((i) => n - (Math.floor(i / group) + 1) * group + (i % group));
  return lineOrder(lines, rows, cols, axis);
}

/** Spinge le celle piene di ogni colonna (su, giù) o riga (sinistra, destra); le vuote finiscono dal lato opposto. */
export function compactOrder(values: Matrix, direction: PushDirection): number[] {
  const rows = values.length;
  const cols = values[0]?.length ?? 0;
  const from = new Array<number>(rows * cols);
  const vertical = direction === "up" || direction === "down";
  const fullFirst = direction === "up" || direction === "left";
  for (let line = 0; line < (vertical ? cols : rows); line++) {
    const cells = range(vertical ? rows : cols).map((i) => (vertical ? i * cols + line : line * cols + i));
    const isFull = (i: number) => values[Math.floor(i / cols)][i % cols] !== "";
    const full = cells.filter(isFull);
    const empty = cells.filter((i) => !isFull(i));
    (fullFirst ? [...full, ...empty] : [...empty, ...full]).forEach((src, i) => (from[cells[i]] = src));
  }
  return from;
}

/**
 * Dove finisce una zona del foglio dopo lo spostamento: la zona stessa se le sue celle si scambiano solo tra
 * loro, null se si sparpagliano e nessun riferimento può più indicarle tutte.
 */
export function rectMover(area: Rect, from: number[]): (r: Rect) => Rect | null {
  const to = new Array<number>(from.length);
  from.forEach((src, dest) => (to[src] = dest));
  const memo = new Map<string, Rect | null>();

  const compute = (r: Rect): Rect | null => {
    const inside = intersect(r, area);
    if (!inside) return r;
    const count = inside.rows * inside.cols;
    let top = Infinity;
    let left = Infinity;
    let bottom = -1;
    let right = -1;
    for (let i = 0; i < inside.rows; i++) {
      for (let j = 0; j < inside.cols; j++) {
        const dest = to[(inside.row - area.row + i) * area.cols + inside.col - area.col + j];
        const row = Math.floor(dest / area.cols);
        const col = dest % area.cols;
        top = Math.min(top, row);
        bottom = Math.max(bottom, row);
        left = Math.min(left, col);
        right = Math.max(right, col);
        if ((bottom - top + 1) * (right - left + 1) > count) return null;
      }
    }
    const moved = { row: area.row + top, col: area.col + left, rows: bottom - top + 1, cols: right - left + 1 };
    if (count === r.rows * r.cols) return moved;
    // Zona a cavallo del bordo: la parte interna deve restare dov'è
    return moved.row === inside.row && moved.col === inside.col && moved.rows === inside.rows && moved.cols === inside.cols ? r : null;
  };

  return (r) => {
    const key = `${r.row},${r.col},${r.rows},${r.cols}`;
    let out = memo.get(key);
    if (out === undefined) memo.set(key, (out = compute(r)));
    return out;
  };
}

export interface RearrangeOptions {
  sheet: string;
  /** Posizione dell'intervallo nel foglio. */
  area: Rect;
  tables: SourceTable[];
  keepFormulas: boolean;
  /** Anche il formato numerico delle celle vuote segue la cella (gli altri formati li sposta l'adattatore). */
  keepFormats: boolean;
  /** Il risultato va altrove: servono tutte le celle, non solo quelle che cambiano. */
  copy?: boolean;
}

export interface RearrangePlan {
  writes: CellWrite[];
  /** Formule diventate valori perché non si potevano spostare. */
  lostFormulas: number;
}

export function planRearrange(grid: Grid, from: number[], o: RearrangeOptions): RearrangePlan {
  const { cols } = o.area;
  const writes: CellWrite[] = [];
  let lostFormulas = 0;
  const move = rectMover(o.area, from);
  const format = (i: number) => String(grid.numberFormats?.[Math.floor(i / cols)]?.[i % cols] ?? "General");

  from.forEach((src, dest) => {
    const row = Math.floor(dest / cols);
    const col = dest % cols;
    const sr = Math.floor(src / cols);
    const sc = src % cols;
    const cell = readCell(grid, sr, sc);
    const same = src === dest && !o.copy;
    const blank = cell.isEmpty && !cell.formula;

    const fmt = (!blank || o.keepFormats) && (o.copy || format(src) !== format(dest)) ? { numberFormat: format(src) } : {};
    if (cell.formula && o.keepFormulas) {
      const formula = relocateFormula(cell.formula, { row: o.area.row + sr, col: o.area.col + sc }, { row: o.area.row + row, col: o.area.col + col }, { sheet: o.sheet, tables: o.tables, move });
      if (formula) {
        if (!same || formula !== cell.formula) writes.push({ row, col, formula, ...fmt });
        return;
      }
      lostFormulas++;
    } else if (same && !cell.formula) return;

    if (!o.copy && !cell.formula) {
      const old = readCell(grid, row, col);
      if (!old.formula && old.value === cell.value && !("numberFormat" in fmt)) return;
    }
    // Un errore riscritto com'è resta un errore; con l'apostrofo diventerebbe testo
    writes.push({ row, col, value: grid.errors?.[sr]?.[sc] ? cell.value : literal(cell.value), ...fmt });
  });
  return { writes, lostFormulas };
}
