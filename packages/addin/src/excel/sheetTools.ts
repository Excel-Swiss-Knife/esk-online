/** Ordina i fogli, Mostra i fogli nascosti, Crea fogli da un elenco. */
import { planNewSheets, sortSheetNames } from "@esk/core";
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
    const ends = [names.indexOf(first), names.indexOf(last)].sort((a, b) => a - b);
    if (ends[0] < 0) throw new ToolError("sheets.changed");
    const group = items.slice(ends[0], ends[1] + 1).filter((s) => s.visibility !== Excel.SheetVisibility.veryHidden);
    let moved = 0;
    sortSheetNames(group.map((s) => s.name), descending).forEach((name, i) => {
      const at = ends[0] + i;
      if (names[at] === name) return;
      names.splice(at, 0, ...names.splice(names.indexOf(name), 1));
      items.find((s) => s.name === name)!.position = at;
      moved++;
    });
    await ctx.sync();
    return moved;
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

/** Aggiunge in fondo alla cartella un foglio per ogni valore distinto dell'intervallo. */
export async function addSheets(target: TargetRange, ignoreHidden: boolean): Promise<{ created: number; existing: string[] }> {
  return Excel.run(async (ctx) => {
    await checkStructure(ctx);
    const rng = getRange(ctx, target);
    // Il testo visualizzato: una data diventa "31/12/2026" e non il suo numero seriale
    rng.load("text,values");
    const items = await readSheets(ctx);
    const hidden = ignoreHidden ? await hiddenCells(ctx, target) : undefined;
    const labels = rng.text.flatMap((row, r) => row.map((x, c) => (hidden?.(r, c) ? "" : /^#+$/.test(x) ? String(rng.values[r][c]) : x)));
    const plan = planNewSheets(labels, items.map((s) => s.name));
    if (plan.create.length > MAX_SHEETS) throw new ToolError("addSheets.tooMany", { count: plan.create.length, max: MAX_SHEETS });
    for (const name of plan.create) ctx.workbook.worksheets.add(name);
    await ctx.sync();
    return { created: plan.create.length, existing: plan.existing };
  });
}
