/**
 * Esecuzione degli strumenti: legge l'intervallo in memoria, chiama la logica di @esk/core
 * e scrive il risultato. È l'unico punto, insieme a range.ts e writes.ts, che usa Office.js.
 */
import {
  columnLetter,
  contiguousBlocksDesc,
  findDuplicateRows,
  planHighlight,
  planSplit,
  planSplitWrites,
  planTrim,
  rowsToProcess,
  type DuplicateAction,
  type DuplicateRowsReport,
  type SplitOptions,
  type TrimOptions,
} from "@esk/core";
import { getRange, type TargetRange } from "./range";
import { applyWrites } from "./writes";

export async function runTrim(target: TargetRange, opts: TrimOptions): Promise<number> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    const rng = getRange(ctx, target);
    rng.load("values,formulas");
    await ctx.sync();
    const writes = planTrim(rng.values, rng.formulas, opts);
    await applyWrites(ctx, sheet, target, writes);
    return writes.length;
  });
}

export interface SplitResult {
  rows: number;
  cols: number;
  insertedCols: number;
}

export async function runSplit(target: TargetRange, opts: SplitOptions): Promise<SplitResult> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    const src = getRange(ctx, target);
    src.load("values,valueTypes");
    await ctx.sync();
    const isError = src.valueTypes.map((r) => r[0] === Excel.RangeValueType.error);
    const plan = planSplit(src.values, opts, isError);

    if (plan.extraCols > 0) {
      sheet.getRangeByIndexes(0, target.col + 1, 1, plan.extraCols).getEntireColumn().insert(Excel.InsertShiftDirection.right);
    }
    const dest = { row: target.row, col: target.col + plan.targetColOffset, rows: target.rows, cols: plan.tokensMax };
    const destRange = sheet.getRangeByIndexes(dest.row, dest.col, dest.rows, dest.cols);
    let existing: (string | number | boolean)[][] | undefined;
    if (!opts.insertCols && !opts.overwrite) {
      destRange.load("values");
      await ctx.sync();
      existing = destRange.values;
    }
    // Come in VBA: formato Testo per evitare che Excel converta i pezzi in date o numeri
    destRange.numberFormat = plan.tokens.map((row) => row.map(() => "@"));
    await applyWrites(ctx, sheet, dest, planSplitWrites(plan, opts, existing));
    return { rows: target.rows, cols: plan.tokensMax, insertedCols: plan.extraCols };
  });
}

/** Nomi delle colonne per la lista "Colonne da confrontare": intestazioni o lettere. */
export async function listColumns(target: TargetRange, hasHeader: boolean): Promise<string[]> {
  return Excel.run(async (ctx) => {
    const letters = Array.from({ length: target.cols }, (_, i) => columnLetter(target.col + i));
    if (!hasHeader) return letters;
    const header = ctx.workbook.worksheets.getItem(target.sheet).getRangeByIndexes(target.row, target.col, 1, target.cols);
    header.load("text");
    await ctx.sync();
    return header.text[0].map((h, i) => (h ? `${h} (${letters[i]})` : letters[i]));
  });
}

export interface DuplicatesRunOptions {
  columns: number[];
  hasHeader: boolean;
  minDupes: number;
  action: DuplicateAction;
  keepFirst: boolean;
  differentColors: boolean;
  color: string;
}

export async function runDuplicates(target: TargetRange, opts: DuplicatesRunOptions): Promise<DuplicateRowsReport> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    const rng = getRange(ctx, target);
    rng.load("values");
    await ctx.sync();
    const result = findDuplicateRows(rng.values, opts);
    const rowRange = (r: number, count = 1) => sheet.getRangeByIndexes(target.row + r, target.col, count, target.cols);

    switch (opts.action) {
      case "highlight": {
        rng.format.fill.clear();
        for (const h of planHighlight(result, opts)) rowRange(h.row).format.fill.color = h.color;
        break;
      }
      case "clear": {
        for (const r of rowsToProcess(result, opts.keepFirst)) rowRange(r).clear(Excel.ClearApplyTo.contents);
        break;
      }
      case "delete": {
        // Come in VBA: si eliminano le celle dell'intervallo spostando su, poi si reinseriscono
        // righe vuote in fondo all'intervallo, così i dati sotto l'intervallo non si spostano.
        for (const [start, count] of contiguousBlocksDesc(rowsToProcess(result, opts.keepFirst))) {
          rowRange(start, count).delete(Excel.DeleteShiftDirection.up);
          const inserted = rowRange(target.rows - count, count).insert(Excel.InsertShiftDirection.down);
          inserted.clear(Excel.ClearApplyTo.all);
        }
        break;
      }
      case "nothing":
        break;
    }
    await ctx.sync();
    return result.report;
  });
}
