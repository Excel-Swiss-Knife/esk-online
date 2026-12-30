/**
 * Ricette: sequenze di strumenti con le loro opzioni, da rilanciare su altre tabelle.
 * Qui stanno la forma dei dati, il file di scambio e la ricerca delle colonne; il calcolo in memoria
 * della sequenza (anteprima e controlli) è in recipeSimulation.ts.
 */
import type { Cell, CellTransform, Grid } from "./cells";
import { valueToText } from "./cells";
import { ifErrorTransform, percentTransform, replaceResultTransform, type IfErrorOptions, type PercentOptions, type ReplaceResultOptions } from "./formulaTools";
import { leadingZerosTransform, roundTransform, textToNumberTransform, type LeadingZerosOptions, type RoundOptions, type TextToNumberOptions } from "./numberTools";
import { recodeTransform, type RecodeOptions } from "./recode";
import {
  accentTransform,
  addTextTransform,
  caseTransform,
  extractTransform,
  replaceCharsTransform,
  type AccentMode,
  type AddTextOptions,
  type CaseOptions,
  type ExtractOptions,
} from "./textTools";
import type { CellValue } from "./types";

/** Strumenti che trasformano una cella alla volta. */
export const CELL_RECIPE_TOOLS = ["case", "accents", "addText", "extract", "replaceChars", "recode", "toNumbers", "zeros", "round", "percent", "ifError", "replaceResult"] as const;
export const RECIPE_TOOLS = [...CELL_RECIPE_TOOLS, "trim", "split", "joinColumns", "duplicates", "deleteLines", "deletePartial", "fill", "emptyCells"] as const;
export type CellRecipeTool = (typeof CELL_RECIPE_TOOLS)[number];
export type RecipeTool = (typeof RECIPE_TOOLS)[number];

export const isRecipeTool = (id: string): id is RecipeTool => (RECIPE_TOOLS as readonly string[]).includes(id);
export const isCellRecipeTool = (id: string): id is CellRecipeTool => (CELL_RECIPE_TOOLS as readonly string[]).includes(id);

/** Una colonna della tabella: per intestazione (`nth` se si ripete, da 0) o, se non ne ha, per posizione da 0. */
export type ColumnRef = { name: string; nth?: number } | { position: number };

export interface RecipeStep {
  tool: RecipeTool;
  /** Le opzioni della maschera, così come sono. */
  options: Record<string, unknown>;
  /** Colonne su cui lavorare; se manca, tutta la tabella. */
  columns?: ColumnRef[];
  /** Colonne da confrontare (Righe duplicate) o da controllare (Righe parzialmente vuote); se manca, tutte. */
  keys?: ColumnRef[];
  /** Lascia stare la riga di intestazione. */
  skipHeader?: boolean;
  /** Passaggio da saltare. */
  off?: boolean;
}

export interface Recipe {
  id: string;
  name: string;
  /** La prima riga della tabella contiene le intestazioni. */
  hasHeader: boolean;
  /** Propone tutto il foglio invece dell'area attorno alla cella. */
  wholeSheet: boolean;
  steps: RecipeStep[];
}

/** Perché uno strumento con queste opzioni non può diventare un passaggio. */
export type StepObstacle = "tool" | "hidden" | "destination" | "nothing" | "partialTable";

/** @param partial lo strumento ha lavorato solo su alcune colonne della tabella */
export function stepObstacle(tool: string, options: Record<string, unknown>, partial: boolean): StepObstacle | undefined {
  if (!isRecipeTool(tool)) return "tool";
  // Quali righe sono nascoste dipende dai filtri del momento
  if (tool === "deleteLines" && (options.hiddenRows || options.hiddenCols)) return "hidden";
  if (tool === "joinColumns" && !options.inPlace) return "destination";
  if (tool === "duplicates") return options.action === "nothing" ? "nothing" : partial ? "partialTable" : undefined;
  return undefined;
}

/** Intestazioni uguali a meno di maiuscole e spazi: un file esportato può averne in più. */
const fold = (s: string) => s.replace(/[\s\u00a0]+/g, " ").trim().toLowerCase();

export const headerTexts = (row: CellValue[]): string[] => row.map((v) => valueToText(v));

/** Riferimento a una colonna da ricordare. */
export function columnRef(headers: string[] | null, col: number): ColumnRef {
  const name = headers && fold(headers[col] ?? "");
  if (!name) return { position: col };
  const nth = headers.slice(0, col).filter((h) => fold(h) === name).length;
  return { name: headers[col].trim(), ...(nth ? { nth } : {}) };
}

/** Sostituzioni scelte dall'utente per le colonne che mancano: chiave del riferimento → intestazione. */
export type ColumnAliases = Record<string, string>;

export const refKey = (ref: ColumnRef): string => ("name" in ref ? `${fold(ref.name)}|${ref.nth ?? 0}` : `#${ref.position}`);

/** Posizione della colonna nella tabella, -1 se non c'è. */
export function findColumn(ref: ColumnRef, headers: string[] | null, count: number, aliases: ColumnAliases = {}): number {
  const at = (name: string, nth: number) => (headers ?? []).map((h, i) => (fold(h) === fold(name) ? i : -1)).filter((i) => i >= 0)[nth] ?? -1;
  if ("position" in ref) {
    if (ref.position < count) return ref.position;
  } else {
    const found = at(ref.name, ref.nth ?? 0);
    if (found >= 0) return found;
  }
  const alias = Object.hasOwn(aliases, refKey(ref)) ? parseColumn(aliases[refKey(ref)]) : undefined;
  if (!alias) return -1;
  return "position" in alias ? (alias.position < count ? alias.position : -1) : at(alias.name, alias.nth ?? 0);
}

/** Testo di un riferimento: "Importo", "Importo [2]" per la seconda con lo stesso nome, "#3" per la terza colonna. */
export const columnText = (ref: ColumnRef): string => ("position" in ref ? `#${ref.position + 1}` : ref.nth ? `${ref.name} [${ref.nth + 1}]` : ref.name);

/** L'inverso di columnText. */
export function parseColumn(x: string): ColumnRef {
  const position = /^#([1-9]\d{0,4})$/.exec(x);
  if (position) return { position: Number(position[1]) - 1 };
  const nth = /^(.+) \[([1-9]\d{0,4})\]$/s.exec(x);
  return nth ? { name: nth[1].trim(), ...(Number(nth[2]) > 1 ? { nth: Number(nth[2]) - 1 } : {}) } : { name: x };
}

/** Elenco di colonne scritto dall'utente, separate da punto e virgola. */
export const parseColumns = (text: string): ColumnRef[] => text.split(";").map((x) => x.trim()).filter(Boolean).map(parseColumn);

/** La trasformazione di uno strumento cella per cella con le opzioni della sua maschera. */
export function recipeTransform(tool: CellRecipeTool, options: Record<string, unknown>): CellTransform {
  const o = options as unknown;
  switch (tool) {
    case "case":
      return caseTransform(o as CaseOptions);
    case "accents":
      return accentTransform((o as { mode: AccentMode }).mode);
    case "addText":
      return addTextTransform(o as AddTextOptions);
    case "extract":
      return extractTransform(o as ExtractOptions);
    case "replaceChars": {
      const x = o as { codes: number[]; action: string; replacement: string; removeUnicode: boolean };
      return replaceCharsTransform({ ...x, replacement: x.action === "replace" ? x.replacement : "" });
    }
    case "recode":
      return recodeTransform(o as RecodeOptions);
    case "toNumbers": {
      const convert = textToNumberTransform(o as TextToNumberOptions);
      // Le voci del clic destro non toccano mai le formule
      return options.constantsOnly ? (cell: Cell) => (cell.formula ? undefined : convert(cell)) : convert;
    }
    case "zeros":
      return leadingZerosTransform(o as LeadingZerosOptions);
    case "round":
      return roundTransform(o as RoundOptions);
    case "percent":
      return percentTransform(o as PercentOptions);
    case "ifError":
      return ifErrorTransform(o as IfErrorOptions);
    case "replaceResult":
      return replaceResultTransform(o as ReplaceResultOptions);
  }
}

/** Le colonne indicate di una griglia, nell'ordine dato. */
export function pickColumns(g: Grid, cols: number[]): Grid {
  const cut = <T>(m: T[][] | undefined) => m?.map((row) => cols.map((c) => row[c]));
  return {
    values: cut(g.values)!,
    formulas: cut(g.formulas),
    text: cut(g.text),
    numberFormats: cut(g.numberFormats),
    errors: cut(g.errors),
    filled: cut(g.filled),
    hidden: g.hidden && ((r, c) => g.hidden!(r, cols[c])),
    decimalSeparator: g.decimalSeparator,
  };
}

/** Nome non ancora usato: "Ricetta", "Ricetta (2)"… */
export function freeName(name: string, used: string[]): string {
  const taken = new Set(used.map(fold));
  let out = name;
  for (let i = 2; taken.has(fold(out)); i++) out = `${name} (${i})`;
  return out;
}

const FILE_TYPE = "esk-routines";
const FILE_VERSION = 1;

/** File da conservare o da dare a un collega. Contiene opzioni e nomi delle colonne, non i dati del foglio. */
export function serializeRecipes(recipes: Recipe[]): string {
  return JSON.stringify({ type: FILE_TYPE, version: FILE_VERSION, recipes: recipes.map(({ id: _, ...r }) => r) }, null, 2);
}

export type RecipesFile = { ok: true; recipes: Omit<Recipe, "id">[] } | { ok: false; reason: "invalid" | "newer" };

const isObject = (x: unknown): x is Record<string, unknown> => typeof x === "object" && x !== null && !Array.isArray(x);

function readRefs(x: unknown): ColumnRef[] | undefined {
  if (x === undefined) return undefined;
  if (!Array.isArray(x) || !x.length) throw new Error("columns");
  const index = (n: unknown): n is number => Number.isInteger(n) && (n as number) >= 0;
  return x.map((ref: unknown): ColumnRef => {
    if (isObject(ref) && typeof ref.name === "string" && (ref.nth === undefined || index(ref.nth))) return { name: ref.name, ...(ref.nth ? { nth: ref.nth } : {}) };
    if (isObject(ref) && index(ref.position)) return { position: ref.position };
    throw new Error("column");
  });
}

function readRecipe(x: unknown): Omit<Recipe, "id"> {
  if (!isObject(x) || typeof x.name !== "string" || !Array.isArray(x.steps)) throw new Error("recipe");
  const steps = x.steps.map((s: unknown): RecipeStep => {
    if (!isObject(s) || typeof s.tool !== "string" || !isObject(s.options)) throw new Error("step");
    if (!isRecipeTool(s.tool)) throw new Error("tool");
    const columns = readRefs(s.columns);
    const keys = readRefs(s.keys);
    return {
      tool: s.tool,
      options: s.options,
      ...(columns ? { columns } : {}),
      ...(keys ? { keys } : {}),
      ...(s.skipHeader ? { skipHeader: true } : {}),
      ...(s.off ? { off: true } : {}),
    };
  });
  return { name: x.name.trim().slice(0, 100) || "?", hasHeader: x.hasHeader !== false, wholeSheet: x.wholeSheet === true, steps };
}

export function parseRecipes(text: string): RecipesFile {
  try {
    const file: unknown = JSON.parse(text.replace(/^\ufeff/, ""));
    if (!isObject(file) || file.type !== FILE_TYPE || typeof file.version !== "number") return { ok: false, reason: "invalid" };
    if (file.version > FILE_VERSION) return { ok: false, reason: "newer" };
    if (!Array.isArray(file.recipes) || !file.recipes.length) return { ok: false, reason: "invalid" };
    return { ok: true, recipes: file.recipes.map(readRecipe) };
  } catch {
    return { ok: false, reason: "invalid" };
  }
}
