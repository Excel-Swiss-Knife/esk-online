/** Strumenti che lavorano sul contenuto delle celle: riempimento, celle vuote, celle duplicate, elenco univoco. */
import {
  findDuplicateCells,
  groupBlocks,
  isDateFormat,
  literal,
  planEmptyCells,
  planFill,
  planHighlight,
  randomFill,
  randomText,
  rowsToProcess,
  uniqueList,
  type CellWrite,
  type DuplicateRowsReport,
  type EmptyCellsOptions,
  type FillOptions,
  type RandomFillOptions,
  type RandomTextOptions,
  type UniqueItem,
  type UniqueListOptions,
} from "@esk/core";
import { t } from "../i18n";
import { ToolError, checkStructure, ownContext } from "./errors";
import { addSheetAfter } from "./newSheet";
import { hiddenCells, loadGrid } from "./grid";
import { SHEET_ROWS, getRange, type CellPosition, type TargetRange } from "./range";
import { applyWrites } from "./writes";

const FORMATS_PER_SYNC = 500;

export async function runFill(target: TargetRange, o: FillOptions, run = ownContext): Promise<number> {
  return run(async (ctx) => {
    const writes = planFill(await loadGrid(ctx, target, true), o);
    await applyWrites(ctx, ctx.workbook.worksheets.getItem(target.sheet), target, writes);
    return writes.length;
  });
}

/** Oltre questo numero di celle la scrittura diventa troppo lenta, soprattutto su Excel web. */
export const MAX_RANDOM_CELLS = 500000;

export async function runRandomFill(target: TargetRange, o: RandomFillOptions, ignoreHidden: boolean, rnd: () => number): Promise<number> {
  return Excel.run(async (ctx) => {
    const hidden = ignoreHidden ? await hiddenCells(ctx, target) : undefined;
    const writes = randomFill(target.rows, target.cols, o, rnd)
      .flatMap((line, row) => line.map((value, col): CellWrite => ({ row, col, value })))
      .filter((w) => !hidden?.(w.row, w.col));
    await applyWrites(ctx, ctx.workbook.worksheets.getItem(target.sheet), target, writes);
    return writes.length;
  });
}

/** I testi pesano più dei numeri: si limitano le celle e i caratteri in tutto. */
const MAX_TEXT_CELLS = 100000;
const MAX_TEXT_CHARS = 10_000_000;
/** Su Excel web una richiesta non può superare ~5 MB. */
const CHARS_PER_WRITE = 1_000_000;

/** Quante celle si possono riempire al massimo, secondo quanto può essere lungo ogni testo. */
export function maxRandomTextCells(o: RandomTextOptions): number {
  const longest = o.kind === "chars" ? o.maxWords * (o.maxChars + 1) : o.kind === "lorem" ? o.maxLorem : 1;
  return Math.min(MAX_TEXT_CELLS, Math.floor(MAX_TEXT_CHARS / longest));
}

export async function runRandomText(target: TargetRange, o: RandomTextOptions, ignoreHidden: boolean, rnd: () => number): Promise<number> {
  return Excel.run(async (ctx) => {
    const hidden = ignoreHidden ? await hiddenCells(ctx, target) : undefined;
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    let count = 0;
    let part: CellWrite[] = [];
    let chars = 0;
    const flush = async () => {
      await applyWrites(ctx, sheet, target, part);
      count += part.length;
      part = [];
      chars = 0;
    };
    for (const [row, line] of randomText(target.rows, target.cols, o, rnd).entries()) {
      line.forEach((text, col) => {
        if (hidden?.(row, col)) return;
        // Deve restare testo anche ciò che somiglia a un numero, a una data o a una formula
        part.push({ row, col, value: literal(text) });
        chars += text.length;
      });
      if (chars >= CHARS_PER_WRITE) await flush();
    }
    await flush();
    return count;
  });
}

/** Svuota le celle che sembrano vuote. Restituisce quante avevano un contenuto invisibile e quante sono state riscritte. */
export async function runEmptyCells(target: TargetRange, o: EmptyCellsOptions, run = ownContext): Promise<{ count: number; written: number }> {
  return run(async (ctx) => {
    const grid = await loadGrid(ctx, target, false);
    const plan = planEmptyCells(grid, o, (r, c) => grid.filled![r][c]);
    await applyWrites(ctx, ctx.workbook.worksheets.getItem(target.sheet), target, plan.writes);
    return { count: plan.count, written: plan.writes.length };
  });
}

/** Stesso nome di ESK desktop. */
export const REPORT_SHEET = "ESK_Report";

export interface DuplicateCellsRunOptions {
  ignoreEmpty: boolean;
  minDupes: number;
  action: "highlight" | "clear" | "nothing";
  keepFirst: boolean;
  differentColors: boolean;
  color: string;
  reportSheet: boolean;
}

export async function runDuplicateCells(target: TargetRange, o: DuplicateCellsRunOptions): Promise<DuplicateRowsReport> {
  return Excel.run(async (ctx) => {
    if (o.reportSheet && target.sheet.toLowerCase() === REPORT_SHEET.toLowerCase()) throw new ToolError("dupCells.isReport", { name: REPORT_SHEET });
    const sheet = ctx.workbook.worksheets.getItem(target.sheet);
    const grid = await loadGrid(ctx, target, false);
    const result = findDuplicateCells(grid.values, o, grid.errors);
    const at = (i: number) => ({ row: Math.floor(i / target.cols), col: i % target.cols });
    const found = result.groups.filter((g) => g.qualified);
    // Il foglio va preparato prima: se la cartella è protetta non si modifica nulla
    const report = o.reportSheet && found.length ? await prepareReport(ctx, target.sheet) : undefined;

    if (o.action === "highlight") {
      getRange(ctx, target).format.fill.clear();
      const byColor = new Map<string, { row: number; col: number }[]>();
      for (const h of planHighlight(result, o)) {
        const list = byColor.get(h.color);
        if (list) list.push(at(h.row));
        else byColor.set(h.color, [at(h.row)]);
      }
      let n = 0;
      for (const [color, cells] of byColor) {
        for (const b of groupBlocks(cells)) {
          sheet.getRangeByIndexes(target.row + b.row, target.col + b.col, b.items.length, b.items[0].length).format.fill.color = color;
          if (++n % FORMATS_PER_SYNC === 0) await ctx.sync();
        }
      }
    } else if (o.action === "clear") {
      await applyWrites(ctx, sheet, target, rowsToProcess(result, o.keepFirst).map((i) => ({ ...at(i), value: "" })));
    }

    if (report) {
      const rows = found
        .map((g) => ({ ...at(g.first), dupes: g.dupes.length }))
        .sort((a, b) => b.dupes - a.dupes)
        .map(({ row, col, dupes }): { item: UniqueItem; dupes: number } => {
          const value = grid.values[row][col];
          const format = grid.numberFormats?.[row]?.[col];
          return { item: { value: value === "" ? t("dupCells.empty") : value, numberFormat: isDateFormat(format) ? String(format) : undefined }, dupes };
        });
      await writeItems(ctx, report, { row: 1, col: 0 }, rows.map((x) => x.item));
      await writeItems(ctx, report, { row: 1, col: 1 }, rows.map((x) => ({ value: x.dupes })));
      const header = report.getRange("A1:B1");
      header.values = [[t("dupCells.h.value"), t("dupCells.h.count")]];
      header.format.font.bold = true;
      report.getRange("A:B").format.autofitColumns();
    }
    await ctx.sync();
    return result.report;
  });
}

/** Foglio di riepilogo vuoto, accanto a quello dei dati: nuovo o ripulito. */
async function prepareReport(ctx: Excel.RequestContext, after: string): Promise<Excel.Worksheet> {
  const sheets = ctx.workbook.worksheets;
  const old = sheets.getItemOrNullObject(REPORT_SHEET);
  const source = sheets.getItem(after);
  source.load("position");
  await ctx.sync();
  if (!old.isNullObject) {
    old.getRange().clear();
    old.visibility = Excel.SheetVisibility.visible;
    return old;
  }
  await checkStructure(ctx);
  const created = sheets.add(REPORT_SHEET);
  created.position = source.position + 1;
  return created;
}

/** Scrive un elenco in verticale. */
async function writeItems(ctx: Excel.RequestContext, sheet: Excel.Worksheet, at: { row: number; col: number }, items: UniqueItem[]): Promise<void> {
  const writes = items.map((x, row): CellWrite => ({ row, col: 0, value: literal(x.value), ...(x.numberFormat ? { numberFormat: x.numberFormat } : {}) }));
  await applyWrites(ctx, sheet, { ...at, rows: items.length, cols: 1 }, writes);
}

export interface UniqueListRunOptions extends UniqueListOptions {
  ignoreHidden: boolean;
  overwrite: boolean;
}

/** Scrive l'elenco univoco a partire da `dest`, oppure in un nuovo foglio se manca. */
export async function runUniqueList(target: TargetRange, dest: CellPosition | null, o: UniqueListRunOptions): Promise<{ count: number; sheet: string }> {
  return Excel.run(async (ctx) => {
    const items = uniqueList(await loadGrid(ctx, target, o.ignoreHidden), o);
    if (!items.length) throw new ToolError("uniqueList.none");

    if (dest) {
      if (dest.row + items.length > SHEET_ROWS) throw new ToolError("uniqueList.noRoom", { count: items.length });
      const sheet = ctx.workbook.worksheets.getItem(dest.sheet);
      if (!o.overwrite) {
        const old = sheet.getRangeByIndexes(dest.row, dest.col, items.length, 1);
        old.load("formulas");
        await ctx.sync();
        if (old.formulas.some((r) => r[0] !== "")) throw new ToolError("join.occupied");
      }
      await writeItems(ctx, sheet, dest, items);
      return { count: items.length, sheet: dest.sheet };
    }

    const { sheet, name } = await addSheetAfter(ctx, target.sheet, "ESK_UniqueList");
    await writeItems(ctx, sheet, { row: 0, col: 0 }, items);
    sheet.getRange("A:A").format.autofitColumns();
    sheet.activate();
    await ctx.sync();
    return { count: items.length, sheet: name };
  });
}
