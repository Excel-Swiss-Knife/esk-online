/** Unpivot (trasponi colonne in righe): i dati li prepara @esk/core, qui si leggono e si scrivono. */
import { literal, unpivot, type CellValue, type UnpivotCell, type UnpivotOptions } from "@esk/core";
import { ToolError } from "./errors";
import { loadGrid } from "./grid";
import { addSheetAfter } from "./newSheet";
import { SHEET_COLS, SHEET_ROWS, type CellPosition, type TargetRange } from "./range";

const CELLS_PER_WRITE = 20000;

export interface UnpivotRunOptions extends UnpivotOptions {
  ignoreHidden: boolean;
  overwrite: boolean;
}

/** Scrive il risultato a partire da `dest`, oppure in un nuovo foglio se manca. */
export async function runUnpivot(target: TargetRange, dest: CellPosition | null, o: UnpivotRunOptions): Promise<{ count: number; excluded: number; sheet: string }> {
  return Excel.run(async (ctx) => {
    const { header, rows, excluded } = unpivot(await loadGrid(ctx, target, o.ignoreHidden), o);
    if (!rows.length) throw new ToolError("unpivot.none");
    const at = dest ?? { row: 0, col: 0 };
    const height = rows.length + 1;
    if (at.row + height > SHEET_ROWS || at.col + header.length > SHEET_COLS) throw new ToolError("unpivot.noRoom", { count: height });

    const { sheet, name } = dest
      ? { sheet: ctx.workbook.worksheets.getItem(dest.sheet), name: dest.sheet }
      : await addSheetAfter(ctx, target.sheet, `${target.sheet.slice(0, 8).trim().replace(/^'/, "_")}_unpivot`);
    if (dest && !o.overwrite) {
      // Basta sapere se c'è qualcosa: leggere tutte le celle sarebbe lento
      const used = sheet.getRangeByIndexes(at.row, at.col, height, header.length).getUsedRangeOrNullObject(true);
      used.load("address");
      await ctx.sync();
      if (!used.isNullObject) throw new ToolError("join.occupied");
    }

    const step = Math.max(1, Math.floor(CELLS_PER_WRITE / header.length));
    for (let start = 0; start < rows.length; start += step) {
      const part = rows.slice(start, start + step);
      const rng = sheet.getRangeByIndexes(at.row + 1 + start, at.col, part.length, header.length);
      // I formati vanno prima dei valori: una cella in formato Testo non converte ciò che riceve dopo
      if (dest || part.some((r) => r.some((c) => c.numberFormat))) rng.numberFormat = part.map((r) => r.map((c) => c.numberFormat ?? "General"));
      rng.values = part.map((r) => r.map(input));
      await ctx.sync();
    }
    const head = sheet.getRangeByIndexes(at.row, at.col, 1, header.length);
    head.values = [header.map(literal)];
    head.format.font.bold = true;
    if (!dest) {
      sheet.getRangeByIndexes(0, 0, height, header.length).format.autofitColumns();
      sheet.freezePanes.freezeRows(1);
      sheet.activate();
    }
    await ctx.sync();
    return { count: rows.length, excluded, sheet: name };
  });
}

/** Un errore riscritto com'è resta un errore; con l'apostrofo diventerebbe testo. */
const input = (c: UnpivotCell): CellValue => (c.error ? c.value : literal(c.value));
