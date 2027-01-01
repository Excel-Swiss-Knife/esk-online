/**
 * Registrazione di una Ricetta: finché è attiva, ogni strumento eseguito diventa un passaggio. Le maschere e le voci
 * del clic destro passano da `recorded`, che confronta l'intervallo usato con la tabella per ricordare le colonne.
 */
import { columnRef, isRecipeTool, stepObstacle, type ColumnRef, type Recipe, type RecipeStep } from "@esk/core";
import { tableAt, tableHeaders, type TableAnchor } from "./excel/recipes";
import type { TargetRange } from "./excel/range";
import { t } from "./i18n";
import { freeRecipeName, newId, saveRecipe } from "./recipes";
import type { ToolId } from "./store";

export interface Recording {
  anchor: TableAnchor;
  hasHeader: boolean;
  steps: RecipeStep[];
  /** Ricetta a cui aggiungere i passaggi, se non è nuova. */
  base?: Recipe;
  /** Avviso sull'ultimo strumento usato. */
  note?: string;
}

let current: Recording | null = null;
const listeners = new Set<() => void>();

function update(next: Recording | null): void {
  current = next;
  listeners.forEach((l) => l());
}

export const getRecording = () => current;
export const isRecording = () => current !== null;

export function subscribeRecording(l: () => void): () => void {
  listeners.add(l);
  return () => listeners.delete(l);
}

export const startRecording = (r: Omit<Recording, "steps" | "note">) => update({ ...r, steps: [] });
export const cancelRecording = () => update(null);

export function noteNotRecorded(note: string): void {
  if (current) update({ ...current, note });
}

/** Toglie l'ultimo passaggio, per chi lo ha annullato con Ctrl+Z. */
export function dropLastStep(): void {
  if (current) update({ ...current, steps: current.steps.slice(0, -1), note: undefined });
}

/** Salva ciò che è stato registrato. Restituisce null se non si può salvare: la registrazione resta aperta. */
export function finishRecording(): Recipe | null {
  if (!current?.steps.length) return null;
  const { base, steps, hasHeader, anchor } = current;
  const recipe: Recipe = base
    ? { ...base, steps: [...base.steps, ...steps] }
    : { id: newId(), name: freeRecipeName(t("recipe.defaultName")), hasHeader, wholeSheet: anchor.wholeSheet, steps };
  if (!saveRecipe(recipe)) return null;
  update(null);
  return recipe;
}

interface UsedTool {
  tool: ToolId;
  options: object;
  target: TargetRange;
  /** Colonne spuntate, relative all'intervallo. */
  keys?: number[];
}

/** Il passaggio corrispondente, o il motivo per cui non si può registrare. */
async function describe(rec: Recording, { tool, options, target, keys }: UsedTool): Promise<{ step?: RecipeStep; note?: string }> {
  const { wholeSheet, destination: _d, ...rest } = structuredClone(options) as Record<string, unknown>;
  if (!isRecipeTool(tool)) return { note: t("recipe.obstacle.tool") };
  const outside = { note: t("recipe.record.outside") };
  const table = await tableAt(rec.anchor);
  if (!table || target.sheet !== table.sheet) return outside;

  const from = target.col - table.col;
  const to = from + target.cols;
  const all = !!wholeSheet || (from <= 0 && to >= table.cols);
  if (!all && (from < 0 || to > table.cols)) return outside;
  if (!wholeSheet && (target.row >= table.row + table.rows || target.row + target.rows <= table.row)) return outside;
  const obstacle = stepObstacle(tool, rest, !all);
  if (obstacle) return { note: t(`recipe.obstacle.${obstacle}`) };

  const headers = rec.hasHeader ? await tableHeaders(table) : null;
  const refs = (cols: number[]): ColumnRef[] => cols.map((c) => columnRef(headers, c));
  const span = Array.from({ length: Math.min(to, table.cols) - Math.max(from, 0) }, (_, i) => Math.max(from, 0) + i);
  const wholeRows = tool === "deleteLines" || tool === "deletePartial";
  // Con "tutta la tabella" una colonna in più il mese dopo finirebbe unita o divisa
  const named = tool === "joinColumns" || tool === "split";
  const step: RecipeStep = { tool, options: rest };
  if ((!all || named) && !wholeRows) step.columns = refs(span);
  if (keys && !(all && keys.length === target.cols)) step.keys = refs(keys.map((k) => k + from).filter((k) => k >= 0 && k < table.cols));
  const skipHeader = rec.hasHeader && !wholeSheet && target.row > table.row && tool !== "deleteLines";
  if (skipHeader) step.skipHeader = true;
  const someRows = !wholeSheet && tool !== "deleteLines" && (target.row > table.row + (skipHeader ? 1 : 0) || target.row + target.rows < table.row + table.rows);
  return { step, note: someRows ? t("recipe.record.allRows") : undefined };
}

/**
 * Esegue uno strumento e, se è in corso una registrazione, ne ricorda il passaggio.
 * @param after con un risultato false il passaggio non si registra; le righe e colonne eliminate del foglio servono a ritrovare la tabella
 */
export async function recorded<T>(used: UsedTool, run: () => Promise<T>, after?: (result: T) => boolean | { rows: number[]; cols: number[] }): Promise<T> {
  if (!current) return run();
  const started = current;
  // Prima di eseguire: dopo, le colonne potrebbero avere un altro nome o un altro posto
  const found = await describe(current, used).catch(() => ({ step: undefined, note: t("recipe.record.outside") }));
  const result = await run();
  const done = after?.(result) ?? true;
  // Nel frattempo la registrazione può essere finita o ricominciata
  if (done === false || !current || current.steps !== started.steps) return result;
  const { anchor } = current;
  const shift = (list: number[], start: number) => start - list.filter((i) => i < start).length;
  update({
    ...current,
    anchor: typeof done === "object" ? { ...anchor, row: shift(done.rows, anchor.row), col: shift(done.cols, anchor.col) } : anchor,
    steps: found.step ? [...current.steps, found.step] : current.steps,
    note: found.note,
  });
  return result;
}
