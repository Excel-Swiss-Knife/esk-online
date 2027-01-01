/**
 * Adattatore Office.js per individuare l'intervallo su cui lavorare.
 * Riproduce il comportamento di ESK desktop: se è selezionata una sola cella si usa l'area
 * dati attorno (FindCurrentRegion), e l'intervallo viene sempre ristretto all'area usata del
 * foglio (RangeResize), così selezionare intere colonne non elabora un milione di righe.
 */
import { currentRegion, intersect, quoteSheetName, rectText, splitAddress, type Rect } from "@esk/core";

export interface TargetRange extends Rect {
  sheet: string;
  /** Indirizzo da mostrare, senza nome del foglio (es. "A1:C20"). */
  address: string;
}

function toRect(range: Excel.Range): Rect {
  return { row: range.rowIndex, col: range.columnIndex, rows: range.rowCount, cols: range.columnCount };
}

/** Lo stesso intervallo con posizione o dimensioni diverse. */
export function resized(target: TargetRange, more: Partial<Rect>): TargetRange {
  const x = { ...target, ...more };
  return { ...x, address: rectText(x) };
}

const RECT_PROPS = "rowIndex,columnIndex,rowCount,columnCount";

export const SHEET_ROWS = 1048576;
export const SHEET_COLS = 16384;

/**
 * Come restringere l'intervallo scelto:
 * - "used": all'area usata del foglio;
 * - "fromTop": all'area usata, tenendo però le righe e le colonne vuote che la precedono;
 * - "fullLines": solo se comprende righe o colonne intere, altrimenti resta com'è;
 * - "none": mai, nemmeno in un foglio vuoto.
 */
export type Clip = "used" | "fromTop" | "fullLines" | "none";

function clipRect(rect: Rect, used: Rect, clip: Clip = "used"): Rect | null {
  if (clip === "none") return rect;
  if (clip === "fullLines" && rect.rows < SHEET_ROWS && rect.cols < SHEET_COLS) return rect;
  return intersect(rect, clip === "fromTop" ? fromTop(used) : used);
}

/** Il rettangolo che va da A1 all'ultima cella di `r`. */
export const fromTop = (r: Rect): Rect => ({ row: 0, col: 0, rows: r.row + r.rows, cols: r.col + r.cols });

/** Restringe un rettangolo all'area usata del foglio; null se non ci sono dati. */
async function resizeToUsed(ctx: Excel.RequestContext, sheet: Excel.Worksheet, rect: Rect, clip?: Clip): Promise<Rect | null> {
  if (clip === "none") return rect;
  const used = sheet.getUsedRangeOrNullObject(true);
  used.load(RECT_PROPS);
  await ctx.sync();
  if (used.isNullObject) return null;
  return clipRect(rect, toRect(used), clip);
}

export interface SelectionOptions {
  expandSingleCell?: boolean | "sheet";
  singleColumn?: boolean;
  clip?: Clip;
}

/**
 * Intervallo a partire dalla selezione corrente.
 * @param expandSingleCell con una sola cella selezionata usa l'area dati attorno ("sheet": tutto il foglio)
 * @param singleColumn dell'area dati attorno tiene solo la colonna della cella (Dividi colonna)
 * @param selectIt seleziona nel foglio l'intervallo trovato, come fa ESK desktop
 */
export async function rangeFromSelection(opts: SelectionOptions & { selectIt?: boolean } = {}): Promise<TargetRange | null> {
  return Excel.run(async (ctx) => {
    const sel = ctx.workbook.getSelectedRange();
    sel.load(RECT_PROPS + ",cellCount");
    const sheet = sel.worksheet;
    sheet.load("name");
    const used = sheet.getUsedRangeOrNullObject(true);
    used.load(RECT_PROPS);
    await ctx.sync();
    if (used.isNullObject && opts.clip !== "none") return null;
    const usedRect = used.isNullObject ? toRect(sel) : toRect(used);
    let rect: Rect | null = toRect(sel);
    if (opts.expandSingleCell === "sheet" && sel.cellCount === 1) {
      rect = fromTop(usedRect);
    } else if (opts.expandSingleCell !== false && sel.cellCount === 1) {
      used.load("values");
      await ctx.sync();
      const r = rect.row - usedRect.row;
      const c = rect.col - usedRect.col;
      if (r >= 0 && c >= 0 && r < usedRect.rows && c < usedRect.cols) {
        const reg = currentRegion(used.values, r, c);
        rect = opts.singleColumn
          ? { row: reg.row + usedRect.row, col: rect.col, rows: reg.rows, cols: 1 }
          : { row: reg.row + usedRect.row, col: reg.col + usedRect.col, rows: reg.rows, cols: reg.cols };
      }
    }
    rect = clipRect(rect, usedRect, opts.clip);
    if (!rect) return null;
    if (opts.selectIt) {
      sheet.getRangeByIndexes(rect.row, rect.col, rect.rows, rect.cols).select();
      await ctx.sync();
    }
    return { ...rect, sheet: sheet.name, address: rectText(rect) };
  });
}

/** Seleziona `after` se nel foglio è ancora selezionato `before`: una selezione diversa è dell'utente e non si tocca. */
export async function moveSelection(before: TargetRange, after: TargetRange): Promise<void> {
  await Excel.run(async (ctx) => {
    const sel = ctx.workbook.getSelectedRange();
    sel.load(RECT_PROPS);
    sel.worksheet.load("name");
    await ctx.sync();
    if (sel.worksheet.name !== before.sheet || rectText(toRect(sel)) !== rectText(before)) return;
    getRange(ctx, after).select();
    await ctx.sync();
  });
}

/** Indirizzo completo del nome del foglio, es. 'Foglio 1'!A1:C20. */
export function fullAddress(t: { sheet: string; address: string }): string {
  return `${/^[\p{L}_][\p{L}\d_]*$/u.test(t.sheet) ? t.sheet : quoteSheetName(t.sheet)}!${t.address}`;
}

/** Foglio indicato nell'indirizzo digitato ("Foglio2!A1"), altrimenti quello attivo. */
function sheetOf(ctx: Excel.RequestContext, address: string): Excel.Worksheet {
  const { sheet } = splitAddress(address);
  return sheet === undefined ? ctx.workbook.worksheets.getActiveWorksheet() : ctx.workbook.worksheets.getItem(sheet);
}

/** Indirizzo digitato dall'utente senza nome del foglio né $, con la virgola come separatore. */
export function cleanAddress(address: string): string {
  return address.replace(/^.*!/, "").replace(/;/g, ",").replace(/\$/g, "").trim();
}

/** Intervallo da un indirizzo digitato dall'utente (es. "B2:B50" o "Foglio2!B2:B50"). */
export async function rangeFromAddress(address: string, clip?: Clip): Promise<TargetRange | null> {
  return Excel.run(async (ctx) => {
    const sheet = sheetOf(ctx, address);
    sheet.load("name");
    const rng = sheet.getRange(cleanAddress(address));
    rng.load(RECT_PROPS);
    await ctx.sync();
    const rect = await resizeToUsed(ctx, sheet, toRect(rng), clip);
    if (!rect) return null;
    return { ...rect, sheet: sheet.name, address: rectText(rect) };
  });
}

export interface CellPosition {
  sheet: string;
  row: number;
  col: number;
}

/** Prima cella di un indirizzo digitato dall'utente. */
export async function cellFromAddress(address: string): Promise<CellPosition> {
  return Excel.run(async (ctx) => {
    const sheet = sheetOf(ctx, address);
    sheet.load("name");
    const cell = sheet.getRange(cleanAddress(address)).getCell(0, 0);
    cell.load("rowIndex,columnIndex");
    await ctx.sync();
    return { sheet: sheet.name, row: cell.rowIndex, col: cell.columnIndex };
  });
}

/** Indirizzo completo della prima cella selezionata. */
export async function selectedCellAddress(): Promise<string> {
  return Excel.run(async (ctx) => {
    const sel = ctx.workbook.getSelectedRange();
    sel.load("rowIndex,columnIndex");
    sel.worksheet.load("name");
    await ctx.sync();
    return fullAddress({ sheet: sel.worksheet.name, address: rectText({ row: sel.rowIndex, col: sel.columnIndex, rows: 1, cols: 1 }) });
  });
}

/** Area usata dell'intero foglio attivo (opzione "Intero foglio") o di quello indicato. */
export async function usedRangeOfActiveSheet(clip?: Clip, name?: string): Promise<TargetRange | null> {
  return Excel.run(async (ctx) => {
    const sheet = name === undefined ? ctx.workbook.worksheets.getActiveWorksheet() : ctx.workbook.worksheets.getItem(name);
    sheet.load("name");
    const used = sheet.getUsedRangeOrNullObject(true);
    used.load(RECT_PROPS);
    await ctx.sync();
    if (used.isNullObject) return null;
    const rect = clip === "fromTop" ? fromTop(toRect(used)) : toRect(used);
    return { ...rect, sheet: sheet.name, address: rectText(rect) };
  });
}

export function getRange(ctx: Excel.RequestContext, t: TargetRange): Excel.Range {
  return ctx.workbook.worksheets.getItem(t.sheet).getRangeByIndexes(t.row, t.col, t.rows, t.cols);
}

const selectionListeners = new Set<() => void>();
let selectionHandlerAdded = false;

/** Avvisa quando la selezione cambia (API comune, funziona su web, Windows e Mac). */
export function onSelectionChanged(handler: () => void): () => void {
  selectionListeners.add(handler);
  if (!selectionHandlerAdded) {
    selectionHandlerAdded = true;
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => {
      selectionListeners.forEach((l) => l());
    });
  }
  return () => {
    selectionListeners.delete(handler);
  };
}

const changeListeners = new Set<() => void>();
let changeHandlerAdded = false;

/** Avvisa quando cambia il contenuto di un foglio, anche con Ctrl+Z. Dove manca ExcelApi 1.9 non avvisa mai. */
export function onContentChanged(handler: () => void): () => void {
  changeListeners.add(handler);
  if (!changeHandlerAdded && Office.context.requirements.isSetSupported("ExcelApi", "1.9")) {
    changeHandlerAdded = true;
    Excel.run(async (ctx) => {
      ctx.workbook.worksheets.onChanged.add(async () => changeListeners.forEach((l) => l()));
      await ctx.sync();
    }).catch(() => {
      changeHandlerAdded = false;
    });
  }
  return () => {
    changeListeners.delete(handler);
  };
}
