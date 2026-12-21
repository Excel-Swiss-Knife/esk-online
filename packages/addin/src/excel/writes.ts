import { groupRuns, type CellWrite, type Rect } from "@esk/core";

/** Oltre questo numero di blocchi si sincronizza a tranche, per restare sotto il limite di ~5 MB per richiesta su Excel web. */
const RUNS_PER_SYNC = 2000;

/**
 * Scrive solo le celle indicate, raggruppando le celle contigue di una riga in un'unica chiamata.
 * Le celle non toccate mantengono formule e formati.
 */
export async function applyWrites(ctx: Excel.RequestContext, sheet: Excel.Worksheet, origin: Rect, writes: CellWrite[]): Promise<void> {
  const values = groupRuns(writes.filter((w) => w.formula === undefined));
  const formulas = groupRuns(writes.filter((w) => w.formula !== undefined));
  let pending = 0;
  const flush = async (force = false) => {
    if (force || ++pending >= RUNS_PER_SYNC) {
      await ctx.sync();
      pending = 0;
    }
  };
  for (const run of values) {
    sheet.getRangeByIndexes(origin.row + run[0].row, origin.col + run[0].col, 1, run.length).values = [run.map((w) => w.value ?? "")];
    await flush();
  }
  for (const run of formulas) {
    sheet.getRangeByIndexes(origin.row + run[0].row, origin.col + run[0].col, 1, run.length).formulas = [run.map((w) => w.formula ?? "")];
    await flush();
  }
  await flush(true);
}
