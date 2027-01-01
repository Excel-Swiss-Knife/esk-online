/** Ordina i fogli, Mostra i fogli nascosti, Crea fogli da un elenco. */
import { planNewSheets, planSheetOrder, type Grid } from "@esk/core";
import { ToolError, checkStructure } from "./errors";
import { hiddenCells } from "./grid";
import { getRange, type TargetRange } from "./range";
import { MAX_SHEETS } from "./splitSheet";

export interface SheetInfo {
  name: string;
  visibility: "Visible" | "Hidden" | "VeryHidden";
}

async function readSheets(ctx: Excel.RequestContext): Promise<Excel.Worksheet[]> {
  const sheets = ctx.workbook.worksheets;
  sheets.load("items/name,items/visibility");
  await ctx.sync();
  return sheets.items;
}

export async function listSheets(): Promise<SheetInfo[]> {
  return Excel.run(async (ctx) => (await readSheets(ctx)).map((s) => ({ name: s.name, visibility: s.visibility as SheetInfo["visibility"] })));
}

/**
 * Ordina i fogli compresi tra `first` e `last` (nomi). Quelli nascosti da una macro ("molto nascosti") non si
 * ordinano, come in ESK desktop. Restituisce quanti fogli sono stati spostati.
 */
export async function sortSheets(first: string, last: string, descending: boolean): Promise<number> {
  return Excel.run(async (ctx) => {
    await checkStructure(ctx);
    const items = await readSheets(ctx);
    const names = items.map((s) => s.name);
    const fixed = new Set(items.filter((s) => s.visibility === Excel.SheetVisibility.veryHidden).map((s) => s.name));
    const order = planSheetOrder(names, fixed, first, last, descending);
    if (!order) throw new ToolError("sheets.changed");
    for (const { name, at } of order.moves) items.find((s) => s.name === name)!.position = at;
    await ctx.sync();
    return order.moves.length;
  });
}

export async function showSheets(chosen: string[], moveToEnd: boolean): Promise<number> {
  return Excel.run(async (ctx) => {
    await checkStructure(ctx);
    const items = await readSheets(ctx);
    const found = items.filter((s) => chosen.includes(s.name) && s.visibility !== Excel.SheetVisibility.visible);
    for (const s of found) {
      s.visibility = Excel.SheetVisibility.visible;
      if (moveToEnd) s.position = items.length - 1;
    }
    await ctx.sync();
    return found.length;
  });
}

/** I nomi da dare ai fogli: il testo visualizzato, così una data diventa "31/12/2026" e non il suo numero seriale. */
export function sheetLabels(grid: Pick<Grid, "text" | "values" | "hidden">): string[] {
  return grid.text!.flatMap((row, r) => row.map((x, c) => (grid.hidden?.(r, c) ? "" : /^#+$/.test(x) ? String(grid.values[r][c]) : x)));
}

/** Aggiunge in fondo alla cartella un foglio per ogni valore distinto dell'intervallo. */
export async function addSheets(target: TargetRange, ignoreHidden: boolean): Promise<{ created: number; existing: string[] }> {
  return Excel.run(async (ctx) => {
    await checkStructure(ctx);
    const rng = getRange(ctx, target);
    rng.load("text,values");
    const items = await readSheets(ctx);
    const hidden = ignoreHidden ? await hiddenCells(ctx, target) : undefined;
    const plan = planNewSheets(sheetLabels({ text: rng.text, values: rng.values, hidden }), items.map((s) => s.name));
    if (plan.create.length > MAX_SHEETS) throw new ToolError("addSheets.tooMany", { count: plan.create.length, max: MAX_SHEETS });
    for (const name of plan.create) ctx.workbook.worksheets.add(name);
    await ctx.sync();
    return { created: plan.create.length, existing: plan.existing };
  });
}
