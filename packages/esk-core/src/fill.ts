/**
 * Riempi le celle vuote, annulla il riempimento e svuota le celle che sembrano vuote — porting di
 * Fill_Cells_Below/Right, UnFill_Below/Right e frmEmptyCells (ESK 26.1.0).
 */
import { literal, readCell, type Grid } from "./cells";
import { isEmpty, type CellWrite } from "./types";
import { transposeGrid } from "./lines";

export interface FillOptions {
  action: "fill" | "unfill";
  direction: "down" | "right";
  /** Riempie anche le celle con una formula che dà risultato vuoto (la formula si perde). */
  nullFormulas: boolean;
}

/** Le celle nascoste non si toccano e non fanno da modello per le altre. */
export function planFill(grid: Grid, o: FillOptions): CellWrite[] {
  if (o.direction === "right") {
    return planFill(transposeGrid(grid), { ...o, direction: "down" }).map((w) => ({ ...w, row: w.col, col: w.row }));
  }
  const out: CellWrite[] = [];
  const cols = grid.values[0]?.length ?? 0;
  for (let col = 0; col < cols; col++) {
    /** Riga dell'ultima cella piena visibile. */
    let last = -1;
    for (let row = 0; row < grid.values.length; row++) {
      if (grid.hidden?.(row, col)) continue;
      const v = grid.values[row][col];
      const isError = !!grid.errors?.[row]?.[col];
      if (o.action === "unfill") {
        if (isEmpty(v)) continue;
        if (last >= 0 && !isError && !grid.errors?.[last]?.[col] && v === grid.values[last][col]) out.push({ row, col, value: "" });
        else last = row;
        continue;
      }
      const cell = readCell(grid, row, col);
      if (!isEmpty(v)) {
        last = row;
        continue;
      }
      if (cell.formula && !o.nullFormulas) {
        // Come in VBA la formula vuota resta, e sotto di lei non c'è nulla da copiare
        last = -1;
        continue;
      }
      if (last < 0) continue;
      const from = grid.values[last][col];
      const format = grid.numberFormats?.[last]?.[col];
      const needsFormat = typeof from === "number" && typeof format === "string" && format !== "General" && grid.numberFormats?.[row]?.[col] === "General";
      out.push({
        row,
        col,
        value: grid.errors?.[last]?.[col] ? from : literal(from),
        ...(needsFormat ? { numberFormat: format } : {}),
      });
    }
  }
  return out;
}

export interface EmptyCellsOptions {
  /** Celle "fantasma": senza contenuto, ma che Excel non riconosce come vuote. */
  ghost: boolean;
  spaces: boolean;
  nonPrintable: boolean;
  nullFormulas: boolean;
}

export interface EmptyCellsPlan {
  writes: CellWrite[];
  /** Celle che avevano un contenuto invisibile (le altre erano già vuote). */
  count: number;
}

/**
 * Celle da svuotare. Le "fantasma" non si distinguono con certezza da quelle vuote, quindi si
 * riscrivono tutte le celle senza contenuto; `typed` dice quali Excel non considera vuote.
 */
export function planEmptyCells(grid: Grid, o: EmptyCellsOptions, typed: (row: number, col: number) => boolean): EmptyCellsPlan {
  const writes: CellWrite[] = [];
  let count = 0;
  const allowed = o.spaces && o.nonPrintable ? /^[\x00-\x20\xa0]+$/ : o.spaces ? /^ +$/ : o.nonPrintable ? /^[\x00-\x1f\xa0]+$/ : /(?!)/;
  for (let row = 0; row < grid.values.length; row++) {
    for (let col = 0; col < grid.values[row].length; col++) {
      if (grid.errors?.[row]?.[col]) continue;
      const v = grid.values[row][col];
      const { formula } = readCell(grid, row, col);
      const ghost = !formula && v === "";
      const clear = formula ? o.nullFormulas && v === "" : ghost ? o.ghost : typeof v === "string" && allowed.test(v);
      if (!clear) continue;
      writes.push({ row, col, value: "" });
      if (!ghost || typed(row, col)) count++;
    }
  }
  return { writes, count };
}
