/** Lettura di un intervallo nella forma usata da @esk/core (Grid). */
import { visibleIndexes, type Grid, type Matrix, type Rect } from "@esk/core";
import { SHEET_COLS, SHEET_ROWS, getRange, type TargetRange } from "./range";

/** Celle lette per richiesta: ogni cella porta 5 proprietà e su Excel web una risposta non può superare ~5 MB. */
const CELLS_PER_READ = 20000;

let decimalSeparator: string | undefined;

async function getDecimalSeparator(ctx: Excel.RequestContext): Promise<string> {
  if (decimalSeparator) return decimalSeparator;
  if (Office.context.requirements.isSetSupported("ExcelApi", "1.11")) {
    const nf = ctx.application.cultureInfo.numberFormat;
    nf.load("numberDecimalSeparator");
    await ctx.sync();
    decimalSeparator = nf.numberDecimalSeparator;
  } else {
    // Excel meno recenti (es. 2019): si usa la lingua dei contenuti di Office
    decimalSeparator = (1.5).toLocaleString(Office.context.contentLanguage || navigator.language).charAt(1);
  }
  return decimalSeparator;
}

/** "Ignora le celle nascoste" richiede ExcelApi 1.9; altrove l'opzione si disattiva. */
export function canSkipHidden(): boolean {
  return Office.context.requirements.isSetSupported("ExcelApi", "1.9");
}

/** Celle nascoste o filtrate dell'intervallo, come SpecialCells(xlCellTypeVisible) in VBA. */
export async function hiddenCells(ctx: Excel.RequestContext, target: TargetRange): Promise<Grid["hidden"]> {
  // Su una cella sola le "celle speciali" si estendono a tutto il foglio, come in VBA
  if (!canSkipHidden() || target.rows * target.cols === 1) return undefined;
  const visible = getRange(ctx, target).getSpecialCellsOrNullObject(Excel.SpecialCellType.visible);
  visible.load("isNullObject");
  await ctx.sync();
  if (visible.isNullObject) return () => true;
  visible.areas.load("items/rowIndex,items/columnIndex,items/rowCount,items/columnCount");
  await ctx.sync();
  // Si nascondono solo righe e colonne intere, quindi bastano i due insiemi
  const rows = new Set<number>();
  const cols = new Set<number>();
  for (const a of visible.areas.items) {
    const lastRow = Math.min(a.rowIndex + a.rowCount, target.row + target.rows);
    const lastCol = Math.min(a.columnIndex + a.columnCount, target.col + target.cols);
    for (let r = Math.max(a.rowIndex, target.row); r < lastRow; r++) rows.add(r - target.row);
    for (let c = Math.max(a.columnIndex, target.col); c < lastCol; c++) cols.add(c - target.col);
  }
  return (r, c) => !rows.has(r) || !cols.has(c);
}

/** Righe e colonne visibili, relative all'intervallo. */
export interface Lines {
  rows: number[];
  cols: number[];
}

export async function visibleLines(ctx: Excel.RequestContext, target: TargetRange): Promise<Lines> {
  const hidden = await hiddenCells(ctx, target);
  if (!hidden) return { rows: visibleIndexes(target.rows, () => false), cols: visibleIndexes(target.cols, () => false) };
  // hidden(r, c) = riga nascosta oppure colonna nascosta: basta una linea visibile nell'altro verso per distinguerle
  for (let r = 0; r < target.rows; r++) {
    for (let c = 0; c < target.cols; c++) {
      if (hidden(r, c)) continue;
      return { rows: visibleIndexes(target.rows, (i) => hidden(i, c)), cols: visibleIndexes(target.cols, (i) => hidden(r, i)) };
    }
  }
  return { rows: [], cols: [] };
}

export async function loadGrid(ctx: Excel.RequestContext, target: TargetRange, ignoreHidden: boolean): Promise<Grid> {
  const grid = {
    values: [] as Grid["values"],
    formulas: [] as Grid["values"],
    text: [] as string[][],
    numberFormats: [] as Grid["values"],
    errors: [] as boolean[][],
    filled: [] as boolean[][],
  };
  const step = Math.max(1, Math.floor(CELLS_PER_READ / target.cols));
  for (let start = 0; start < target.rows; start += step) {
    const part = getRange(ctx, { ...target, row: target.row + start, rows: Math.min(step, target.rows - start) });
    part.load("values,formulas,text,numberFormat,valueTypes");
    await ctx.sync();
    grid.values.push(...part.values);
    grid.formulas.push(...part.formulas);
    grid.text.push(...part.text);
    grid.numberFormats.push(...part.numberFormat);
    grid.errors.push(...part.valueTypes.map((row) => row.map((x) => x === Excel.RangeValueType.error)));
    grid.filled.push(...part.valueTypes.map((row) => row.map((x) => x !== Excel.RangeValueType.empty)));
  }
  return {
    ...grid,
    decimalSeparator: await getDecimalSeparator(ctx),
    hidden: ignoreHidden ? await hiddenCells(ctx, target) : undefined,
  };
}

/** Dati letti per l'anteprima: tutto l'intervallo, o le prime righe se è troppo grande. */
export interface PreviewData {
  grid: Grid;
  target: TargetRange;
  /** Righe lette, se non sono tutte. */
  onlyRows?: number;
}

/** @param maxCells celle da leggere al massimo; le colonne si leggono sempre tutte */
export async function loadPreview(target: TargetRange, ignoreHidden: boolean, maxCells = CELLS_PER_READ): Promise<PreviewData> {
  const read = async (limit: number): Promise<PreviewData> => {
    const rows = Math.min(target.rows, Math.max(1, Math.floor(limit / target.cols)));
    const grid = await Excel.run((ctx) => loadGrid(ctx, { ...target, rows }, ignoreHidden));
    return { grid, target, ...(rows < target.rows ? { onlyRows: rows } : {}) };
  };
  try {
    return await read(maxCells);
  } catch {
    // Con testi molto lunghi Excel web può rifiutare la risposta: si riprova con meno righe
    return read(1000);
  }
}

/** Valori attuali di un'area, per l'anteprima. */
export async function loadValues(sheet: string, area: Rect): Promise<Matrix> {
  return Excel.run(async (ctx) => {
    const rng = ctx.workbook.worksheets.getItem(sheet).getRangeByIndexes(area.row, area.col, area.rows, area.cols);
    rng.load("values");
    await ctx.sync();
    return rng.values;
  });
}

/**
 * Contenuto di un intervallo, per riconoscerlo se torna com'era. Se è grande bastano le ultime righe: eliminando o inserendo
 * qualcosa cambiano. Si guarda anche la riga e la colonna dopo, dove finisce ciò che si inserisce in fondo.
 */
export async function fingerprint(target: TargetRange): Promise<string> {
  const end = Math.min(target.row + target.rows + 1, SHEET_ROWS);
  const cols = Math.min(target.cols + 1, SHEET_COLS - target.col);
  const rows = Math.min(end - target.row, Math.max(2, Math.floor(CELLS_PER_READ / cols)));
  return Excel.run(async (ctx) => {
    const rng = getRange(ctx, { ...target, row: end - rows, rows, cols });
    rng.load("formulas");
    await ctx.sync();
    return JSON.stringify(rng.formulas);
  });
}

/** Oltre questo numero di celle l'anteprima non controlla se la destinazione è libera: lo fa comunque l'esecuzione. */
export const MAX_CHECKED = 200000;

/** Quante celle di un'area contengono già qualcosa, formule comprese. */
export async function countOccupied(sheet: string, area: Rect): Promise<number> {
  return Excel.run(async (ctx) => {
    const rng = ctx.workbook.worksheets.getItem(sheet).getRangeByIndexes(area.row, area.col, area.rows, area.cols);
    rng.load("formulas");
    await ctx.sync();
    return rng.formulas.reduce((n, row) => n + row.filter((v) => v !== "").length, 0);
  });
}

/** Tutto l'intervallo, senza scrivere nulla. */
export async function loadWholeGrid(target: TargetRange, ignoreHidden: boolean): Promise<Grid> {
  return Excel.run((ctx) => loadGrid(ctx, target, ignoreHidden));
}
