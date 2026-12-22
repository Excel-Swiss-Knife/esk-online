/**
 * Adattatore Office.js per individuare l'intervallo su cui lavorare.
 * Riproduce il comportamento di ESK desktop: se è selezionata una sola cella si usa l'area
 * dati attorno (FindCurrentRegion), e l'intervallo viene sempre ristretto all'area usata del
 * foglio (RangeResize), così selezionare intere colonne non elabora un milione di righe.
 */
import { columnLetter, currentRegion, intersect, type Rect } from "@esk/core";

export interface TargetRange extends Rect {
  sheet: string;
  /** Indirizzo da mostrare, senza nome del foglio (es. "A1:C20"). */
  address: string;
}

export function rectAddress(r: Rect): string {
  const tl = `${columnLetter(r.col)}${r.row + 1}`;
  if (r.rows === 1 && r.cols === 1) return tl;
  return `${tl}:${columnLetter(r.col + r.cols - 1)}${r.row + r.rows}`;
}

function toRect(range: Excel.Range): Rect {
  return { row: range.rowIndex, col: range.columnIndex, rows: range.rowCount, cols: range.columnCount };
}

const RECT_PROPS = "rowIndex,columnIndex,rowCount,columnCount";

/** Restringe un rettangolo all'area usata del foglio; null se non ci sono dati. */
async function resizeToUsed(ctx: Excel.RequestContext, sheet: Excel.Worksheet, rect: Rect): Promise<Rect | null> {
  const used = sheet.getUsedRangeOrNullObject(true);
  used.load(RECT_PROPS);
  await ctx.sync();
  if (used.isNullObject) return null;
  return intersect(rect, toRect(used));
}

/**
 * Intervallo a partire dalla selezione corrente.
 * @param expandSingleCell con una sola cella selezionata usa l'area dati attorno
 * @param singleColumn dell'area dati attorno tiene solo la colonna della cella (Dividi colonna)
 * @param selectIt seleziona nel foglio l'intervallo trovato, come fa ESK desktop
 */
export async function rangeFromSelection(opts: { expandSingleCell?: boolean; singleColumn?: boolean; selectIt?: boolean } = {}): Promise<TargetRange | null> {
  return Excel.run(async (ctx) => {
    const sel = ctx.workbook.getSelectedRange();
    sel.load(RECT_PROPS + ",cellCount");
    const sheet = sel.worksheet;
    sheet.load("name");
    const used = sheet.getUsedRangeOrNullObject(true);
    used.load(RECT_PROPS);
    await ctx.sync();
    if (used.isNullObject) return null;
    const usedRect = toRect(used);
    let rect: Rect | null = toRect(sel);
    if (opts.expandSingleCell !== false && sel.cellCount === 1) {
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
    rect = intersect(rect, usedRect);
    if (!rect) return null;
    if (opts.selectIt) {
      sheet.getRangeByIndexes(rect.row, rect.col, rect.rows, rect.cols).select();
      await ctx.sync();
    }
    return { ...rect, sheet: sheet.name, address: rectAddress(rect) };
  });
}

/** Indirizzo digitato dall'utente senza nome del foglio né $, con la virgola come separatore. */
export function cleanAddress(address: string): string {
  return address.replace(/^.*!/, "").replace(/;/g, ",").replace(/\$/g, "").trim();
}

/** Intervallo da un indirizzo digitato dall'utente (es. "B2:B50"), sul foglio attivo. */
export async function rangeFromAddress(address: string): Promise<TargetRange | null> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    const rng = sheet.getRange(cleanAddress(address));
    rng.load(RECT_PROPS);
    await ctx.sync();
    const rect = await resizeToUsed(ctx, sheet, toRect(rng));
    if (!rect) return null;
    return { ...rect, sheet: sheet.name, address: rectAddress(rect) };
  });
}

/** Area usata dell'intero foglio attivo (opzione "Intero foglio"). */
export async function usedRangeOfActiveSheet(): Promise<TargetRange | null> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    const used = sheet.getUsedRangeOrNullObject(true);
    used.load(RECT_PROPS);
    await ctx.sync();
    if (used.isNullObject) return null;
    const rect = toRect(used);
    return { ...rect, sheet: sheet.name, address: rectAddress(rect) };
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
