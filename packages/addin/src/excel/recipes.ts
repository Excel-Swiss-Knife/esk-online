/**
 * Le Ricette in Excel: tabella su cui lavorare, dati per l'anteprima ed esecuzione. I passaggi usano le stesse
 * funzioni degli strumenti, tutte nello stesso contesto, così un solo Ctrl+Z li annulla insieme.
 */
import {
  columnBlocks,
  findColumn,
  headerTexts,
  isCellRecipeTool,
  rectText,
  recipeTransform,
  stepObstacle,
  type ColumnAliases,
  type ColumnRef,
  type EmptyCellsOptions,
  type FillOptions,
  type Recipe,
  type RecipeInput,
  type RecipeStep,
  type SplitOptions,
  type TrimOptions,
} from "@esk/core";
import { t } from "../i18n";
import { runEmptyCells, runFill } from "./cellContents";
import { ToolError, type Runner } from "./errors";
import { loadPreview, type PreviewData } from "./grid";
import { runDeleteLines, runDeletePartial, type DeleteLinesOptions } from "./lines";
import { fromTop, getRange, rangeFromSelection, usedRangeOfActiveSheet, type TargetRange } from "./range";
import { runCells, runDuplicates, runJoin, runSplit, runTrim, type DuplicatesRunOptions, type JoinRunOptions } from "./tools";

/** Righe di dati sotto la tabella, dopo una riga vuota: di solito l'utente vuole anche quelle. */
export async function rowsBelow(target: TargetRange): Promise<number> {
  const used = await usedRangeOfActiveSheet(undefined, target.sheet);
  return used ? Math.max(0, used.row + used.rows - target.row - target.rows) : 0;
}

export async function tableHeaders(target: TargetRange): Promise<string[]> {
  return Excel.run((ctx) => firstRow(ctx, target));
}

async function firstRow(ctx: Excel.RequestContext, target: TargetRange): Promise<string[]> {
  const row = getRange(ctx, { ...target, rows: 1 });
  row.load("values");
  await ctx.sync();
  return headerTexts(row.values[0]);
}

/** Posto della tabella da registrare. Tra un passaggio e l'altro cambia, quindi si ricorda solo dove comincia. */
export interface TableAnchor {
  sheet: string;
  row: number;
  col: number;
  wholeSheet: boolean;
}

/** La tabella com'è adesso. */
export async function tableAt(anchor: TableAnchor): Promise<TargetRange | null> {
  if (anchor.wholeSheet) return usedRangeOfActiveSheet(undefined, anchor.sheet);
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(anchor.sheet);
    const used = sheet.getUsedRangeOrNullObject(true);
    used.load("rowIndex,columnIndex,rowCount,columnCount");
    // Come Ctrl+A in Excel: il blocco di celle piene attorno
    const region = sheet.getRangeByIndexes(anchor.row, anchor.col, 1, 1).getSurroundingRegion();
    region.load("rowIndex,columnIndex,rowCount,columnCount");
    await ctx.sync();
    if (used.isNullObject) return null;
    const rect = { row: region.rowIndex, col: region.columnIndex, rows: region.rowCount, cols: region.columnCount };
    return { ...rect, sheet: anchor.sheet, address: rectText(rect) };
  });
}

/** Area attorno alla cella selezionata, o l'intervallo selezionato; con wholeSheet tutto il foglio attivo. */
export const recipeTable = (wholeSheet: boolean) => (wholeSheet ? usedRangeOfActiveSheet() : rangeFromSelection());

/** Celle del resto del foglio da guardare al massimo per sapere se una riga è vuota davvero. */
const MAX_OUTSIDE = 200000;

/** Dati per calcolare la Ricetta in memoria. */
export async function loadRecipeInput(target: TargetRange, recipe: Recipe, wholeSheet: boolean): Promise<{ data: PreviewData; input: RecipeInput }> {
  const active = recipe.steps.filter((s) => !s.off);
  const data = await loadPreview(target, active.some((s) => s.options.ignoreHidden || s.tool === "fill"));
  const input: RecipeInput = { grid: data.grid, row: target.row, col: target.col, wholeSheet, partial: data.onlyRows !== undefined };
  if (!active.some((s) => s.tool === "deleteLines")) return { data, input };

  const used = await usedRangeOfActiveSheet("fromTop", target.sheet);
  if (!used) return { data, input };
  const rows = Math.min(used.rows, Math.max(target.row + data.grid.values.length, Math.floor(MAX_OUTSIDE / used.cols)));
  const formulas = await Excel.run(async (ctx) => {
    const rng = getRange(ctx, { ...used, rows });
    rng.load("formulas");
    await ctx.sync();
    return rng.formulas;
  });
  const busyRows = new Set<number>();
  const busyCols = new Set<number>();
  const filledAbove = new Set<number>();
  const filledLeft = new Set<number>();
  formulas.forEach((line, r) =>
    line.forEach((v, c) => {
      if (v === "") return;
      const inRows = r >= target.row && r < target.row + target.rows;
      const inCols = c >= target.col && c < target.col + target.cols;
      if (r < target.row) filledAbove.add(r);
      if (c < target.col) filledLeft.add(c);
      if (inRows && !inCols) busyRows.add(r - target.row);
      if (inCols && !inRows) busyCols.add(c - target.col);
    }),
  );
  return { data, input: { ...input, busyRows, busyCols, filledAbove, filledLeft } };
}

export type RecipeRun = { ok: true; steps: number } | { ok: false; step: number; done: number; error: unknown };

/** Excel riunisce in un solo Ctrl+Z tutte le modifiche di un contesto (ExcelApi 1.20). */
export const oneUndo = () => Office.context.requirements.isSetSupported("ExcelApi", "1.20");

/** Esegue i passaggi attivi. Se uno non riesce si ferma lì: i precedenti restano. */
export async function runRecipe(target: TargetRange, recipe: Recipe, wholeSheet: boolean, aliases: ColumnAliases, progress: (step: number) => void): Promise<RecipeRun> {
  const batch = async (ctx: Excel.RequestContext): Promise<RecipeRun> => {
    const protection = ctx.workbook.worksheets.getItem(target.sheet).protection;
    protection.load("protected");
    await ctx.sync();
    if (protection.protected) throw new ToolError("recipe.protected");
    let table = target;
    let done = 0;
    for (const [i, step] of recipe.steps.entries()) {
      if (step.off) continue;
      progress(done + 1);
      try {
        table = await runStep(ctx, table, recipe, step, wholeSheet, aliases);
      } catch (error) {
        return { ok: false, step: i, done, error };
      }
      done++;
    }
    return { ok: true, steps: done };
  };
  return oneUndo() ? Excel.run({ mergeUndoGroup: true }, batch) : Excel.run(batch);
}

const part = (table: TargetRange, more: Partial<TargetRange>): TargetRange => {
  const x = { ...table, ...more };
  return { ...x, address: rectText(x) };
};

/** Esegue un passaggio e restituisce la tabella com'è diventata. */
async function runStep(ctx: Excel.RequestContext, table: TargetRange, recipe: Recipe, step: RecipeStep, wholeSheet: boolean, aliases: ColumnAliases): Promise<TargetRange> {
  const run: Runner = (batch) => batch(ctx);
  const o = step.options as unknown;
  const obstacle = stepObstacle(step.tool, step.options, !!step.columns);
  if (obstacle) throw new ToolError(`recipe.obstacle.${obstacle}`);
  if (table.rows < 1 || table.cols < 1) throw new ToolError("recipe.problem.empty");

  const headers = recipe.hasHeader && (step.columns || step.keys) ? await firstRow(ctx, table) : null;
  const find = (refs: ColumnRef[] | undefined): number[] =>
    refs
      ? [
          ...new Set(
            refs.map((ref) => {
              const col = findColumn(ref, headers, table.cols, aliases);
              if (col < 0) throw new ToolError("recipe.problem.missing", { name: "name" in ref ? ref.name : `#${ref.position + 1}` });
              return col;
            }),
          ),
        ]
      : Array.from({ length: table.cols }, (_, i) => i);
  const cols = find(step.columns);
  const keys = find(step.keys);

  const skip = recipe.hasHeader && step.skipHeader ? 1 : 0;
  if (table.rows <= skip) return table;
  const area = part(table, { row: table.row + skip, rows: table.rows - skip });
  const blocks = columnBlocks(cols).map(([start, count]) => part(area, { col: area.col + start, cols: count }));

  if (isCellRecipeTool(step.tool)) {
    const transform = recipeTransform(step.tool, step.options);
    for (const b of blocks) await runCells(b, transform, !!step.options.ignoreHidden, step.tool === "ifError", run);
    return table;
  }
  switch (step.tool) {
    case "trim":
      for (const b of blocks) await runTrim(b, o as TrimOptions, run);
      return table;
    case "fill":
      for (const b of blocks) await runFill(b, o as FillOptions, run);
      return table;
    case "emptyCells":
      for (const b of blocks) await runEmptyCells(b, o as EmptyCellsOptions, run);
      return table;
    case "split": {
      if (cols.length !== 1) throw new ToolError("split.oneColumn");
      const x = o as SplitOptions;
      const r = await runSplit(blocks[0], x, run);
      const end = cols[0] + (x.keepOriginal ? 1 : 0) + r.cols;
      return part(table, { cols: Math.max(table.cols + r.insertedCols, end) });
    }
    case "joinColumns": {
      if (cols.length < 2) throw new ToolError("join.min.columns");
      const r = await runJoin(area, { ...(o as JoinRunOptions), axis: "columns", inPlace: true }, cols, run);
      if (!r.ok) throw new ToolError(`join.${r.reason}`);
      return part(table, { cols: table.cols - r.removed });
    }
    case "duplicates": {
      const x = o as DuplicatesRunOptions & { useMinDupes: boolean };
      const r = await runDuplicates(area, { ...x, columns: keys, minDupes: x.useMinDupes ? Math.max(1, x.minDupes) : 0 }, run);
      return part(table, { rows: table.rows - r.deleted });
    }
    case "deletePartial":
      return part(table, { rows: table.rows - (await runDeletePartial(area, { ...(o as { hasHeader: boolean; advanced: boolean }), columns: keys }, run)) });
    case "deleteLines": {
      const x = o as DeleteLinesOptions & { useFirstRows: boolean; useFirstCols: boolean };
      const span = wholeSheet ? part(area, fromTop(area)) : area;
      const { lines } = await runDeleteLines(span, { ...x, firstRows: x.useFirstRows ? x.firstRows : 0, firstCols: x.useFirstCols ? x.firstCols : 0 }, run);
      const before = (list: number[], start: number) => list.filter((i) => i < start).length;
      const inside = (list: number[], start: number, count: number) => list.filter((i) => i >= start && i < start + count).length;
      return part(table, {
        row: table.row - before(lines.rows, table.row),
        col: table.col - before(lines.cols, table.col),
        rows: table.rows - inside(lines.rows, table.row, table.rows),
        cols: table.cols - inside(lines.cols, table.col, table.cols),
      });
    }
  }
  throw new ToolError("recipe.problem.invalid");
}

/** Descrizione di un errore durante l'esecuzione. */
export function errorText(e: unknown): string {
  if (e instanceof ToolError) return t(e.key, e.params);
  return e instanceof Error ? e.message : String(e);
}

