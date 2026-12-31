/**
 * Esecuzione degli strumenti: legge l'intervallo in memoria, chiama la logica di @esk/core
 * e scrive il risultato. È l'unico punto, insieme a range.ts e writes.ts, che usa Office.js.
 */
import {
  columnLetter,
  joinTooLong,
  joinWrites,
  pickColumns,
  planCells,
  planJoin,
  contiguousBlocksDesc,
  findDuplicateRows,
  planHighlight,
  planSplit,
  planSplitWrites,
  planTrim,
  rowsToProcess,
  type CellTransform,
  type DuplicateAction,
  type DuplicateRowsReport,
  type JoinOptions,
  type SplitOptions,
  type TrimOptions,
} from "@esk/core";
import { ownContext } from "./errors";
import { hiddenCells, loadGrid } from "./grid";
import { cleanAddress, getRange, type TargetRange } from "./range";
import { applyWrites } from "./writes";

export async function runTrim(target: TargetRange, opts: TrimOptions & { ignoreHidden?: boolean }, run = ownContext): Promise<number> {
  return run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    const rng = getRange(ctx, target);
    rng.load("values,formulas");
    await ctx.sync();
    const hidden = opts.ignoreHidden ? await hiddenCells(ctx, target) : undefined;
    const writes = planTrim(rng.values, rng.formulas, opts, hidden);
    await applyWrites(ctx, sheet, target, writes);
    return writes.length;
  });
}

/** Esegue uno strumento che trasforma una cella alla volta. Restituisce il numero di celle modificate. */
export async function runCells(target: TargetRange, transform: CellTransform, ignoreHidden: boolean, includeErrors = false, run = ownContext): Promise<number> {
  return run(async (ctx) => {
    const grid = await loadGrid(ctx, target, ignoreHidden);
    const writes = planCells(grid, transform, includeErrors);
    await applyWrites(ctx, ctx.workbook.worksheets.getItem(target.sheet), target, writes);
    return writes.length;
  });
}

export interface JoinRunOptions extends JoinOptions {
  ignoreHidden: boolean;
  /** Prima cella del risultato, sullo stesso foglio (se non è inPlace). */
  destination: string;
  overwrite: boolean;
}

/** `removed`: colonne (o righe) eliminate, tutte dentro l'intervallo. */
export type JoinOutcome = { ok: true; count: number; removed: number } | { ok: false; reason: "tooLong" | "occupied" | "destinationDeleted" };

/** @param order colonne da unire, relative all'intervallo e nell'ordine voluto; se manca, tutte (solo per colonne, sul posto) */
export async function runJoin(target: TargetRange, opts: JoinRunOptions, order?: number[], run = ownContext): Promise<JoinOutcome> {
  return run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    const byCols = opts.axis === "columns";
    const loaded = await loadGrid(ctx, target, opts.ignoreHidden);
    const plan = planJoin(order ? pickColumns(loaded, order) : loaded, opts);
    if (joinTooLong(plan)) return { ok: false, reason: "tooLong" };

    if (order) {
      plan.clear = plan.clear.map((w) => ({ ...w, col: order[w.col] }));
      plan.remove = plan.remove.map((i) => order[i]).sort((a, b) => a - b);
    }
    let dest = { row: target.row, col: target.col + (order?.[0] ?? 0), rows: byCols ? target.rows : 1, cols: byCols ? 1 : target.cols };
    if (!opts.inPlace) {
      const first = sheet.getRange(cleanAddress(opts.destination)).getCell(0, 0);
      first.load("rowIndex,columnIndex");
      await ctx.sync();
      dest = { ...dest, row: first.rowIndex, col: first.columnIndex };
      // Il risultato finirebbe in una colonna (o riga) che sta per essere eliminata
      const lost = byCols
        ? plan.remove.some((i) => target.col + i === dest.col)
        : plan.remove.some((i) => target.row + i === dest.row);
      if (lost) return { ok: false, reason: "destinationDeleted" };
      if (!opts.overwrite) {
        const destRange = sheet.getRangeByIndexes(dest.row, dest.col, dest.rows, dest.cols);
        destRange.load("formulas");
        await ctx.sync();
        if (destRange.formulas.some((r) => r.some((v) => v !== ""))) return { ok: false, reason: "occupied" };
      }
    }
    // Prima si svuotano gli originali, poi si scrive: la destinazione può stare tra le celle svuotate
    await applyWrites(ctx, sheet, target, plan.clear);
    await applyWrites(ctx, sheet, dest, joinWrites(plan, opts.axis));
    for (const [start, count] of contiguousBlocksDesc(plan.remove)) {
      if (byCols) sheet.getRangeByIndexes(0, target.col + start, 1, count).getEntireColumn().delete(Excel.DeleteShiftDirection.left);
      else sheet.getRangeByIndexes(target.row + start, 0, count, 1).getEntireRow().delete(Excel.DeleteShiftDirection.up);
    }
    await ctx.sync();
    return { ok: true, count: plan.results.length, removed: plan.remove.length };
  });
}

export interface SplitResult {
  rows: number;
  cols: number;
  insertedCols: number;
}

export async function runSplit(target: TargetRange, opts: SplitOptions, run = ownContext): Promise<SplitResult> {
  return run(async (ctx) => {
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

export async function runDuplicates(target: TargetRange, opts: DuplicatesRunOptions, run = ownContext): Promise<DuplicateRowsReport & { deleted: number }> {
  return run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    const rng = getRange(ctx, target);
    rng.load("values");
    await ctx.sync();
    const result = findDuplicateRows(rng.values, opts);
    let deleted = 0;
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
          deleted += count;
        }
        break;
      }
      case "nothing":
        break;
    }
    await ctx.sync();
    return { ...result.report, deleted };
  });
}
