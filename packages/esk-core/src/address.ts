import type { Rect } from "./region";

/** Lettera di colonna da indice (0 → A, 25 → Z, 26 → AA). */
export function columnLetter(index: number): string {
  let n = index + 1;
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Indice di colonna da lettera (A → 0). */
export function columnIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** Raggruppa le scritture per riga in blocchi di colonne contigue, per ridurre le chiamate a Excel. */
export function groupRuns<T extends { row: number; col: number }>(items: T[]): T[][] {
  const sorted = [...items].sort((a, b) => a.row - b.row || a.col - b.col);
  const runs: T[][] = [];
  for (const it of sorted) {
    const run = runs[runs.length - 1];
    const last = run?.[run.length - 1];
    if (last && last.row === it.row && last.col + 1 === it.col) run.push(it);
    else runs.push([it]);
  }
  return runs;
}

/** Rettangolo di elementi, riga per riga. */
export interface Block<T> {
  row: number;
  col: number;
  items: T[][];
}

/**
 * Come groupRuns, ma unisce anche le righe consecutive con le stesse colonne: una colonna di
 * 10.000 celle diventa una sola chiamata a Excel invece di 10.000.
 */
export function groupBlocks<T extends { row: number; col: number }>(items: T[], maxCells = 20000): Block<T>[] {
  const blocks: Block<T>[] = [];
  const open = new Map<string, Block<T>>();
  for (const run of groupRuns(items)) {
    const key = `${run[0].col}:${run.length}`;
    const b = open.get(key);
    if (b && b.row + b.items.length === run[0].row && (b.items.length + 1) * run.length <= maxCells) {
      b.items.push(run);
    } else {
      const nb = { row: run[0].row, col: run[0].col, items: [run] };
      blocks.push(nb);
      open.set(key, nb);
    }
  }
  return blocks;
}

/** Indirizzo A1 di un rettangolo (es. "A1:C20"). */
export function rectText(r: Rect): string {
  const tl = `${columnLetter(r.col)}${r.row + 1}`;
  return r.rows === 1 && r.cols === 1 ? tl : `${tl}:${columnLetter(r.col + r.cols - 1)}${r.row + r.rows}`;
}
