import { groupBlocks, type Block, type CellWrite, type Rect } from "@esk/core";

/** Oltre questi limiti si sincronizza a tranche, per restare sotto ~5 MB per richiesta su Excel web. */
const BLOCKS_PER_SYNC = 2000;
const CELLS_PER_SYNC = 20000;

/**
 * Scrive solo le celle indicate, raggruppando quelle contigue in un'unica chiamata.
 * Le celle non toccate mantengono formule e formati.
 */
export async function applyWrites(ctx: Excel.RequestContext, sheet: Excel.Worksheet, origin: Rect, writes: CellWrite[]): Promise<void> {
  let blocks = 0;
  let cells = 0;
  const apply = async (group: CellWrite[], set: (rng: Excel.Range, b: Block<CellWrite>) => void) => {
    for (const b of groupBlocks(group, CELLS_PER_SYNC)) {
      set(sheet.getRangeByIndexes(origin.row + b.row, origin.col + b.col, b.items.length, b.items[0].length), b);
      cells += b.items.length * b.items[0].length;
      if (++blocks >= BLOCKS_PER_SYNC || cells >= CELLS_PER_SYNC) {
        await ctx.sync();
        blocks = cells = 0;
      }
    }
  };
  // I formati vanno prima dei valori: una cella in formato Testo non converte ciò che riceve dopo
  await apply(writes.filter((w) => w.numberFormat !== undefined), (rng, b) => {
    rng.numberFormat = b.items.map((row) => row.map((w) => w.numberFormat));
  });
  await apply(writes.filter((w) => w.formula === undefined && w.value !== undefined), (rng, b) => {
    rng.values = b.items.map((row) => row.map((w) => w.value));
  });
  await apply(writes.filter((w) => w.formula !== undefined), (rng, b) => {
    rng.formulas = b.items.map((row) => row.map((w) => w.formula));
  });
  await ctx.sync();
}
