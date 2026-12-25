import { BUILD } from "./build";

/** Stato minimo condiviso tra i comandi del ribbon e il task pane (stesso runtime). */
export type ToolId =
  | "case"
  | "accents"
  | "split"
  | "addText"
  | "trim"
  | "extract"
  | "replaceChars"
  | "recode"
  | "toNumbers"
  | "zeros"
  | "round"
  | "joinColumns"
  | "joinRows"
  | "percent"
  | "duplicates"
  | "deleteLines"
  | "deletePartial"
  | "insertRows"
  | "insertColumns"
  | "mirror"
  | "randomSort"
  | "copyVisible"
  | "fill"
  | "emptyCells"
  | "duplicateCells"
  | "uniqueList"
  | "compact"
  | "shuffle"
  | "randomFill"
  | "ifError"
  | "replaceResult"
  | "splitSheet"
  | "sheetIndex"
  | "addSheets"
  | "sortSheets"
  | "showSheets";

export type Category = "text" | "numbers" | "rows" | "cells" | "sheets";

/** Elenco completo o di una sola categoria. */
export type ListId = "home" | `category-${Category}`;

/** Schermata del riquadro: un elenco o uno strumento. */
export type ViewId = ListId | ToolId;

export function isList(view: ViewId): view is ListId {
  return view === "home" || view.startsWith("category-");
}

type Listener = (view: ViewId) => void;
let current: ViewId = "home";
let lastList: ListId = "home";
const listeners = new Set<Listener>();

export function getView(): ViewId {
  return current;
}

/** Elenco da cui si è arrivati allo strumento, per tornare indietro. */
export function getLastList(): ListId {
  return lastList;
}

export function setView(view: ViewId): void {
  if (isList(view)) lastList = view;
  current = view;
  listeners.forEach((l) => l(view));
}

export function subscribeView(l: Listener): () => void {
  listeners.add(l);
  return () => listeners.delete(l);
}

/** La versione DEV sta sullo stesso sito di quella pubblica e ne condivide l'archivio: le opzioni vanno tenute separate. */
const optionsPrefix = BUILD.channel === "dev" ? "esk-dev.options" : "esk.options";

/** Opzioni dell'ultimo utilizzo, come "Ultime" in ESK desktop. Restano nel browser dell'utente. */
export function loadOptions<T>(tool: ToolId, defaults: T): T {
  try {
    const raw = localStorage.getItem(`${optionsPrefix}.${tool}`);
    return raw ? { ...defaults, ...JSON.parse(raw) } : defaults;
  } catch {
    return defaults;
  }
}

export function saveOptions<T>(tool: ToolId, options: T): void {
  try {
    localStorage.setItem(`${optionsPrefix}.${tool}`, JSON.stringify(options));
  } catch {
    /* archiviazione non disponibile: si ignora */
  }
}
