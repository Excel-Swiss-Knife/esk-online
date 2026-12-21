import { isEmpty, type Matrix } from "./types";

export interface Rect {
  row: number;
  col: number;
  rows: number;
  cols: number;
}

/**
 * Equivalente di Range.CurrentRegion: il blocco di celle non vuote attorno a una cella,
 * delimitato da righe e colonne vuote. Usato quando l'utente seleziona una sola cella
 * (FindCurrentRegion in VBA).
 * @param values valori di un'area che contiene la cella (ad esempio l'intervallo usato del foglio)
 */
export function currentRegion(values: Matrix, row: number, col: number): Rect {
  const nRows = values.length;
  const nCols = nRows ? values[0].length : 0;
  const filled = (r: number, c: number) => r >= 0 && c >= 0 && r < nRows && c < nCols && !isEmpty(values[r][c]);
  let top = row, bottom = row, left = col, right = col;
  let changed = true;
  while (changed) {
    changed = false;
    const anyInRow = (r: number) => {
      for (let c = left - 1; c <= right + 1; c++) if (filled(r, c)) return true;
      return false;
    };
    const anyInCol = (c: number) => {
      for (let r = top - 1; r <= bottom + 1; r++) if (filled(r, c)) return true;
      return false;
    };
    if (top > 0 && anyInRow(top - 1)) { top--; changed = true; }
    if (bottom < nRows - 1 && anyInRow(bottom + 1)) { bottom++; changed = true; }
    if (left > 0 && anyInCol(left - 1)) { left--; changed = true; }
    if (right < nCols - 1 && anyInCol(right + 1)) { right++; changed = true; }
  }
  return { row: top, col: left, rows: bottom - top + 1, cols: right - left + 1 };
}

/** Intersezione di due rettangoli, o null. */
export function intersect(a: Rect, b: Rect): Rect | null {
  const row = Math.max(a.row, b.row);
  const col = Math.max(a.col, b.col);
  const bottom = Math.min(a.row + a.rows, b.row + b.rows);
  const right = Math.min(a.col + a.cols, b.col + b.cols);
  if (bottom <= row || right <= col) return null;
  return { row, col, rows: bottom - row, cols: right - col };
}
