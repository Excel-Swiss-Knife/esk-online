/** Compatta, Specchia, Mescola e Ordina in modo casuale: l'ordine arriva da @esk/core, qui si leggono e si spostano le celle. */
import { planRearrange, readCell, type Grid, type SourceTable } from "@esk/core";
import { ToolError } from "./errors";
import { loadGrid } from "./grid";
import { SHEET_COLS, SHEET_ROWS, getRange, type CellPosition, type TargetRange } from "./range";
import { readMerges, readTables } from "./structure";
import { applyWrites } from "./writes";

/** Celle per richiesta: i formati di una cella occupano circa 500 byte, il limite su Excel web è ~5 MB. */
const FORMATS_PER_SYNC = 5000;

export interface RearrangeRunOptions {
  keepFormulas: boolean;
  /** Anche carattere, riempimento e allineamento seguono le celle. I bordi restano dove sono. */
  keepFormats: boolean;
}

export interface RearrangeResult {
  count: number;
  lostFormulas: number;
}

export interface CopyDestination {
  cell: CellPosition;
  overwrite: boolean;
}

/** Ciò che serve sapere del foglio per dire in anticipo quali formule si perderebbero. */
export interface RearrangeContext {
  merged: boolean;
  spill: boolean;
  tables: SourceTable[];
}

export async function readRearrangeContext(target: TargetRange): Promise<RearrangeContext> {
  return Excel.run(async (ctx) => ({
    merged: (await readMerges(ctx, target)).length > 0,
    spill: await hasSpill(ctx, target),
    tables: await readTables(ctx, target),
  }));
}

/** Formule che uno spostamento sul posto trasformerebbe in valori, pur chiedendo di mantenerle. */
export function countLostFormulas(grid: Grid, from: number[], target: TargetRange, context: RearrangeContext): number {
  if (context.spill) return countFormulas(grid);
  return planRearrange(grid, from, { sheet: target.sheet, area: target, tables: context.tables, keepFormulas: true, keepFormats: false }).lostFormulas;
}

/** @param dest se manca le celle si spostano sul posto */
export async function runRearrange(target: TargetRange, order: (grid: Grid) => number[], o: RearrangeRunOptions, dest?: CopyDestination): Promise<RearrangeResult> {
  return Excel.run(async (ctx) => {
    if (!dest && (await readMerges(ctx, target)).length) throw new ToolError("rearrange.merged");
    const out: TargetRange = dest ? { ...target, ...dest.cell } : target;
    if (out.row + out.rows > SHEET_ROWS || out.col + out.cols > SHEET_COLS) throw new ToolError("rearrange.noRoom");
    if (dest && !dest.overwrite) {
      const old = getRange(ctx, out);
      old.load("formulas");
      await ctx.sync();
      if (old.formulas.some((r) => r.some((v) => v !== ""))) throw new ToolError("join.occupied");
    }

    const grid = await loadGrid(ctx, target, false);
    const from = order(grid);
    // Una formula che si espande su più celle non si può spostare in mezzo ad altri dati
    const spill = o.keepFormulas && (await hasSpill(ctx, target));
    const plan = planRearrange(grid, from, {
      sheet: target.sheet,
      area: target,
      tables: o.keepFormulas ? await readTables(ctx, target) : [],
      keepFormulas: o.keepFormulas && !spill,
      keepFormats: o.keepFormats,
      copy: !!dest,
    });
    const moved = from.some((src, i) => src !== i);
    const formats = o.keepFormats && (moved || dest) ? await readFormats(ctx, target) : undefined;

    if (formats) await writeFormats(ctx, out, from.map((src) => formats[src]));
    await applyWrites(ctx, ctx.workbook.worksheets.getItem(out.sheet), out, plan.writes);
    return { count: plan.writes.length || (formats ? from.length : 0), lostFormulas: spill ? countFormulas(grid) : plan.lostFormulas };
  });
}

function countFormulas(grid: Grid): number {
  return grid.values.reduce((n, row, r) => n + row.filter((_, c) => readCell(grid, r, c).formula).length, 0);
}

async function hasSpill(ctx: Excel.RequestContext, target: TargetRange): Promise<boolean> {
  if (!Office.context.requirements.isSetSupported("ExcelApi", "1.12")) return false;
  const rng = getRange(ctx, target);
  rng.load("hasSpill");
  await ctx.sync();
  // null = solo alcune celle
  return rng.hasSpill !== false;
}

/** Tranche di righe intere, con al massimo FORMATS_PER_SYNC celle. */
function parts(target: TargetRange): TargetRange[] {
  const step = Math.max(1, Math.floor(FORMATS_PER_SYNC / target.cols));
  return Array.from({ length: Math.ceil(target.rows / step) }, (_, i) => ({ ...target, row: target.row + i * step, rows: Math.min(step, target.rows - i * step) }));
}

/** Toglie le proprietà che Excel non sa dire (null, ad esempio con più colori nella stessa cella). */
function known<T extends object>(x: T | undefined): T {
  return Object.fromEntries(Object.entries(x ?? {}).filter(([, v]) => v !== null && v !== undefined)) as T;
}

async function readFormats(ctx: Excel.RequestContext, target: TargetRange): Promise<Excel.SettableCellProperties[]> {
  const out: Excel.SettableCellProperties[] = [];
  for (const part of parts(target)) {
    const props = getRange(ctx, part).getCellProperties({
      format: {
        fill: { color: true },
        font: { name: true, size: true, color: true, bold: true, italic: true, strikethrough: true, underline: true },
        horizontalAlignment: true,
        verticalAlignment: true,
        wrapText: true,
        indentLevel: true,
      },
    });
    await ctx.sync();
    for (const { format } of props.value.flat()) {
      const { fill, font, ...rest } = format ?? {};
      // Excel restituisce bianco anche per "nessun riempimento": scriverlo nasconderebbe la griglia
      const color = fill?.color && fill.color.toUpperCase() !== "#FFFFFF" ? { fill: { color: fill.color } } : {};
      out.push({ format: { ...known(rest), font: known(font), ...color } });
    }
  }
  return out;
}

async function writeFormats(ctx: Excel.RequestContext, target: TargetRange, formats: Excel.SettableCellProperties[]): Promise<void> {
  getRange(ctx, target).format.fill.clear();
  let next = 0;
  for (const part of parts(target)) {
    getRange(ctx, part).setCellProperties(Array.from({ length: part.rows }, () => formats.slice(next, (next += part.cols))));
    await ctx.sync();
  }
}
