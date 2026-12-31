/** Eliminazione e inserimento di righe e colonne intere. La logica sta in esk-core/src/lines.ts. */
import {
  contiguousBlocksDesc,
  intersect,
  markFilled,
  partiallyEmptyRows,
  planDeletions,
  planInsertions,
  readCell,
  rectText,
  subtotalLines,
  totalInserted,
  transposeGrid,
  type Grid,
  type InsertOptions,
  type Insertion,
  type Rect,
} from "@esk/core";
import { t } from "../i18n";
import { ToolError, ownContext } from "./errors";
import { loadGrid, visibleLines } from "./grid";
import { SHEET_COLS, SHEET_ROWS, fromTop, getRange, type TargetRange } from "./range";

export type Axis = "rows" | "columns";

const OPERATIONS_PER_SYNC = 200;
const CELLS_PER_READ = 50000;

/** `count` righe (o colonne) intere del foglio a partire da `start`. */
function wholeLines(sheet: Excel.Worksheet, axis: Axis, start: number, count: number): Excel.Range {
  return axis === "rows" ? sheet.getRangeByIndexes(start, 0, count, 1).getEntireRow() : sheet.getRangeByIndexes(0, start, 1, count).getEntireColumn();
}

/** Filtri con righe nascoste, del foglio e delle tabelle. */
async function activeFilters(ctx: Excel.RequestContext, sheet: Excel.Worksheet): Promise<Excel.AutoFilter[]> {
  if (!Office.context.requirements.isSetSupported("ExcelApi", "1.9")) return [];
  sheet.tables.load("items/name");
  sheet.autoFilter.load("isDataFiltered");
  await ctx.sync();
  const filters = [sheet.autoFilter, ...sheet.tables.items.map((x) => x.autoFilter)];
  filters.forEach((f) => f.load("isDataFiltered"));
  await ctx.sync();
  return filters.filter((f) => f.isDataFiltered);
}

/**
 * Elimina le righe o colonne intere indicate (indici del foglio, in ordine crescente).
 * Con un filtro attivo Excel, eliminando più righe insieme, salta quelle nascoste: si va una riga alla volta, come VBA.
 */
async function deleteLines(ctx: Excel.RequestContext, sheet: Excel.Worksheet, axis: Axis, lines: number[], oneByOne: boolean): Promise<void> {
  const blocks = oneByOne ? [...lines].reverse().map((i) => [i, 1] as const) : contiguousBlocksDesc(lines);
  let n = 0;
  for (const [start, count] of blocks) {
    wholeLines(sheet, axis, start, count).delete(axis === "rows" ? Excel.DeleteShiftDirection.up : Excel.DeleteShiftDirection.left);
    if (++n % OPERATIONS_PER_SYNC === 0) await ctx.sync();
  }
  await ctx.sync();
}

export interface DeleteLinesOptions {
  emptyRows: boolean;
  emptyCols: boolean;
  /** Considera vuote anche le celle con formule che danno risultato vuoto. */
  nullFormulas: boolean;
  hiddenRows: boolean;
  hiddenCols: boolean;
  /** Trasforma le formule del foglio in valori prima di eliminare righe o colonne nascoste. */
  valuesFirst: boolean;
  /** Prime N righe e colonne del foglio (0 = nessuna). */
  firstRows: number;
  firstCols: number;
}

export interface DeleteLinesResult {
  rows: number;
  cols: number;
  /** Quali righe e colonne del foglio, prima dell'eliminazione. */
  lines: { rows: number[]; cols: number[] };
  filterRemoved: boolean;
}

/** Righe e colonne di un'area che contengono qualcosa, come indici del foglio. */
async function filledLines(ctx: Excel.RequestContext, sheet: Excel.Worksheet, data: Rect, nullFormulas: boolean): Promise<{ rows: Set<number>; cols: Set<number> }> {
  const rows = new Set<number>();
  const cols = new Set<number>();
  const step = Math.max(1, Math.floor(CELLS_PER_READ / data.cols));
  for (let start = 0; start < data.rows; start += step) {
    const part = sheet.getRangeByIndexes(data.row + start, data.col, Math.min(step, data.rows - start), data.cols);
    part.load(nullFormulas ? "values" : "formulas");
    await ctx.sync();
    markFilled(nullFormulas ? { values: part.values, formulas: [] } : { values: [], formulas: part.formulas }, data.row + start, nullFormulas, rows, cols);
  }
  return { rows, cols: new Set([...cols].map((c) => data.col + c)) };
}

const span = (start: number, count: number) => Array.from({ length: count }, (_, i) => start + i);

export async function runDeleteLines(target: TargetRange, o: DeleteLinesOptions, run = ownContext): Promise<DeleteLinesResult> {
  const nothing = { rows: 0, cols: 0, lines: { rows: [], cols: [] }, filterRemoved: false };
  return run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    const usedRange = sheet.getUsedRangeOrNullObject(true);
    usedRange.load("rowIndex,columnIndex,rowCount,columnCount");
    await ctx.sync();
    if (usedRange.isNullObject) return nothing;
    const used: Rect = { row: usedRange.rowIndex, col: usedRange.columnIndex, rows: usedRange.rowCount, cols: usedRange.columnCount };

    const rows: number[] = [];
    const cols: number[] = [];
    // Si legge da A1: l'area usata potrebbe non contare le formule con risultato vuoto
    const data = fromTop(used);
    if (o.emptyRows || o.emptyCols) {
      // Una riga è vuota se lo è in tutto il foglio, non solo nell'intervallo: eliminandola non si perde nulla
      const filled = await filledLines(ctx, sheet, data, o.nullFormulas);
      if (o.emptyRows) rows.push(...span(target.row, target.rows).filter((r) => !filled.rows.has(r)));
      if (o.emptyCols) cols.push(...span(target.col, target.cols).filter((c) => !filled.cols.has(c)));
    }

    const hiddenToo = o.hiddenRows || o.hiddenCols;
    const area = intersect(target, used);
    if (hiddenToo && area) {
      // Si guarda anche una riga e una colonna oltre i dati, di solito visibili: se lo sono solo quelle, i dati sono tutti nascosti
      const ext: TargetRange = { ...target, ...used, rows: Math.min(used.rows + 1, SHEET_ROWS - used.row), cols: Math.min(used.cols + 1, SHEET_COLS - used.col) };
      const visible = await visibleLines(ctx, ext);
      if (!visible.rows.length || !visible.cols.length) throw new ToolError("deleteLines.allHidden");
      const vr = new Set(visible.rows.map((r) => used.row + r));
      const vc = new Set(visible.cols.map((c) => used.col + c));
      if (o.hiddenRows) rows.push(...span(area.row, area.rows).filter((r) => !vr.has(r)));
      if (o.hiddenCols) cols.push(...span(area.col, area.cols).filter((c) => !vc.has(c)));
    }

    const delRows = planDeletions(rows, o.firstRows);
    const delCols = planDeletions(cols, o.firstCols);
    if (!delRows.length && !delCols.length) return nothing;

    const filters = await activeFilters(ctx, sheet);
    if (hiddenToo) {
      // Tolto il filtro si possono eliminare blocchi interi e incollare i valori anche nelle righe nascoste
      filters.forEach((f) => f.clearCriteria());
      if (o.valuesFirst) usedRange.copyFrom(usedRange, Excel.RangeCopyType.values);
      await ctx.sync();
    }
    const oneByOne = filters.length > 0 && !hiddenToo;
    await deleteLines(ctx, sheet, "rows", delRows, oneByOne);
    await deleteLines(ctx, sheet, "columns", delCols, false);
    return { rows: delRows.length, cols: delCols.length, lines: { rows: delRows, cols: delCols }, filterRemoved: hiddenToo && filters.length > 0 };
  });
}

/** Elimina le righe in cui tutte le colonne scelte sono vuote. Restituisce quante ne ha eliminate. */
export async function runDeletePartial(target: TargetRange, o: { columns: number[]; hasHeader: boolean; advanced: boolean }, run = ownContext): Promise<number> {
  return run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    const rows = partiallyEmptyRows(await loadGrid(ctx, target, false), o).map((r) => target.row + r);
    if (!rows.length) return 0;
    await deleteLines(ctx, sheet, "rows", rows, (await activeFilters(ctx, sheet)).length > 0);
    return rows.length;
  });
}

/** Etichetta del subtotale di un blocco. In `grid` le righe sono le linee tra cui si inserisce. */
export function subtotalLabel(grid: Grid, o: Pick<InsertOptions, "where" | "key">, x: Insertion): string {
  return o.where === "change" ? t("insert.totalOf", { value: readCell(grid, x.from, o.key).text }).trim() : t("insert.subtotalLabel");
}

/** Inserisce righe o colonne intere, con subtotali o riempimento. Restituisce quante ne ha inserite. */
export async function runInsert(target: TargetRange, axis: Axis, o: InsertOptions): Promise<number> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    const used = sheet.getUsedRange(true);
    used.load("rowIndex,columnIndex,rowCount,columnCount");
    const loaded = await loadGrid(ctx, target, false);
    const byRows = axis === "rows";
    // Da qui in poi "linea" è la riga (o colonna) da inserire e "campo" quella che la incrocia
    const grid = byRows ? loaded : transposeGrid(loaded);
    const plan = planInsertions(grid.values, o);
    const total = totalInserted(plan);
    if (!total) return 0;
    const end = byRows ? used.rowIndex + used.rowCount : used.columnIndex + used.columnCount;
    if (end + total > (byRows ? SHEET_ROWS : SHEET_COLS)) throw new ToolError(byRows ? "insert.tooMany.rows" : "insert.tooMany.columns", { count: total });

    const start = byRows ? target.row : target.col;
    const width = byRows ? target.cols : target.rows;
    /** Rettangolo di `n` linee dalla linea `line`, sui campi da `field` in poi. */
    const rect = (line: number, n: number, field: number, fields: number): Rect =>
      byRows ? { row: start + line, col: target.col + field, rows: n, cols: fields } : { row: target.row + field, col: start + line, rows: fields, cols: n };
    const rangeOf = (r: Rect) => sheet.getRangeByIndexes(r.row, r.col, r.rows, r.cols);
    const sums = o.extra === "subtotal" ? subtotalLines(grid, o) : [];

    let n = 0;
    // Dal fondo: gli inserimenti successivi spostano ciò che è già scritto, e Excel aggiorna le formule
    for (const x of [...plan].reverse()) {
      wholeLines(sheet, axis, start + x.after + 1, x.count).insert(byRows ? Excel.InsertShiftDirection.down : Excel.InsertShiftDirection.right);
      if (o.extra === "fill") {
        rangeOf(rect(x.after + 1, x.count, 0, width)).copyFrom(rangeOf(rect(x.after, 1, 0, width)), Excel.RangeCopyType.all);
      } else if (o.extra === "subtotal") {
        rangeOf(rect(x.after + 1, 1, 0, 1)).values = [[subtotalLabel(grid, o, x)]];
        for (const f of sums) rangeOf(rect(x.after + 1, 1, f, 1)).formulas = [[`=SUBTOTAL(9,${rectText(rect(x.from, x.after - x.from + 1, f, 1))})`]];
      }
      n += 1 + sums.length;
      if (n >= OPERATIONS_PER_SYNC) {
        await ctx.sync();
        n = 0;
      }
    }
    await ctx.sync();
    return total;
  });
}

/** Nomi delle righe dell'intervallo, con il primo valore che contengono (al massimo le prime 200). */
export async function listRows(target: TargetRange): Promise<string[]> {
  return Excel.run(async (ctx) => {
    const part = getRange(ctx, { ...target, rows: Math.min(target.rows, 200), cols: Math.min(target.cols, 20) });
    part.load("text");
    await ctx.sync();
    return part.text.map((row, i) => {
      const first = row.find((x) => x !== "");
      return first ? `${target.row + i + 1} (${first})` : String(target.row + i + 1);
    });
  });
}
