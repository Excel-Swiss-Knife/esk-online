/** Copia/incolla solo le celle visibili — porting di frmCopyPasteVisibleCells (ESK 26.1.0). */
import { groupBlocks, isDateFormat, pairRuns, type CellValue } from "@esk/core";
import { ToolError } from "./errors";
import { loadGrid, visibleLines } from "./grid";
import type { CellPosition, TargetRange } from "./range";

export interface CopyVisibleOptions {
  keepFormats: boolean;
  overwrite: boolean;
}

const SHEET_ROWS = 1048576;
const SHEET_COLS = 16384;
const COPIES_PER_SYNC = 300;

/** Le prime `count` righe (o colonne) visibili del foglio a partire da `start`. */
async function visibleFrom(ctx: Excel.RequestContext, sheet: Excel.Worksheet, axis: "rows" | "cols", start: number, count: number): Promise<number[]> {
  const limit = axis === "rows" ? SHEET_ROWS : SHEET_COLS;
  const out: number[] = [];
  for (let at = start; out.length < count; ) {
    const size = Math.min(Math.max(count - out.length, 200), 5000, limit - at);
    if (size <= 0) throw new ToolError("copyVisible.noRoom");
    // Come in VBA vale anche l'altezza (o larghezza) zero, che è come appaiono le righe filtrate
    let hidden: boolean[];
    if (axis === "rows") {
      const p = sheet.getRangeByIndexes(at, 0, size, 1).getRowProperties({ rowHidden: true, format: { rowHeight: true } });
      await ctx.sync();
      hidden = p.value.map((x) => !!x.rowHidden || x.format?.rowHeight === 0);
    } else {
      const p = sheet.getRangeByIndexes(0, at, 1, size).getColumnProperties({ columnHidden: true, format: { columnWidth: true } });
      await ctx.sync();
      hidden = p.value.map((x) => !!x.columnHidden || x.format?.columnWidth === 0);
    }
    for (let i = 0; i < size && out.length < count; i++) if (!hidden[i]) out.push(at + i);
    at += size;
  }
  return out;
}

/** Copia le celle visibili nelle celle visibili a partire dalla destinazione. Restituisce quante ne ha copiate. */
export async function copyVisible(source: TargetRange, dest: CellPosition, o: CopyVisibleOptions): Promise<number> {
  return Excel.run(async (ctx) => {
    const src = ctx.workbook.worksheets.getItem(source.sheet);
    const dst = ctx.workbook.worksheets.getItem(dest.sheet);

    const { rows: srcRows, cols: srcCols } = await visibleLines(ctx, source);
    if (!srcRows.length || !srcCols.length) throw new ToolError("copyVisible.nothingVisible");

    const dstRows = await visibleFrom(ctx, dst, "rows", dest.row, srcRows.length);
    const dstCols = await visibleFrom(ctx, dst, "cols", dest.col, srcCols.length);

    // Si copia un blocco alla volta: se partenza e arrivo si toccano si leggerebbero celle già sovrascritte
    if (source.sheet === dest.sheet) {
      const rows = new Set(srcRows.map((r) => source.row + r));
      const cols = new Set(srcCols.map((c) => source.col + c));
      if (dstRows.some((r) => rows.has(r)) && dstCols.some((c) => cols.has(c))) throw new ToolError("copyVisible.overlap");
    }

    const box = {
      sheet: dest.sheet,
      address: "",
      row: dstRows[0],
      col: dstCols[0],
      rows: dstRows[dstRows.length - 1] - dstRows[0] + 1,
      cols: dstCols[dstCols.length - 1] - dstCols[0] + 1,
    };
    const old = o.overwrite && o.keepFormats ? undefined : await loadGrid(ctx, box, false);
    if (!o.overwrite && dstRows.some((r) => dstCols.some((c) => old!.formulas![r - box.row][c - box.col] !== ""))) {
      throw new ToolError("copyVisible.occupied");
    }

    if (!o.keepFormats) {
      // Senza formati una data in una cella "Generale" apparirebbe come numero: si copia solo quel formato
      const from = await loadGrid(ctx, source, false);
      const dates: { row: number; col: number; format: CellValue }[] = [];
      srcRows.forEach((r, i) =>
        srcCols.forEach((c, j) => {
          const format = from.numberFormats![r][c];
          if (isDateFormat(format) && old!.numberFormats![dstRows[i] - box.row][dstCols[j] - box.col] === "General") {
            dates.push({ row: dstRows[i], col: dstCols[j], format });
          }
        }),
      );
      let n = 0;
      for (const b of groupBlocks(dates)) {
        dst.getRangeByIndexes(b.row, b.col, b.items.length, b.items[0].length).numberFormat = b.items.map((row) => row.map((x) => x.format));
        if (++n % COPIES_PER_SYNC === 0) await ctx.sync();
      }
    }

    let n = 0;
    const colRuns = pairRuns(srcCols, dstCols);
    for (const r of pairRuns(srcRows, dstRows)) {
      for (const c of colRuns) {
        const from = src.getRangeByIndexes(source.row + r.src, source.col + c.src, r.count, c.count);
        const to = dst.getRangeByIndexes(r.dst, c.dst, r.count, c.count);
        if (o.keepFormats) to.copyFrom(from, Excel.RangeCopyType.formats);
        // copyFrom, a differenza di values, non reinterpreta i testi: "007" resta "007"
        to.copyFrom(from, Excel.RangeCopyType.values);
        if (++n % COPIES_PER_SYNC === 0) await ctx.sync();
      }
    }
    await ctx.sync();
    return srcRows.length * srcCols.length;
  });
}
