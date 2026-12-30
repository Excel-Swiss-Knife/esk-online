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
  | "unpivot"
  | "sql"
  | "sheetIndex"
  | "addSheets"
  | "sortSheets"
  | "showSheets";

export type Category = "text" | "numbers" | "rows" | "cells" | "sheets";

/** Elenco completo o di una sola categoria. */
export type ListId = "home" | `category-${Category}`;

/** Schermata del riquadro: un elenco, le informazioni sul programma o uno strumento. */
export type ViewId = ListId | "info" | ToolId;

export function isList(view: ViewId): view is ListId {
  return view === "home" || view.startsWith("category-");
}

export function isTool(view: ViewId): view is ToolId {
  return !isList(view) && view !== "info";
}

type Listener = (view: ViewId, notice: string | null) => void;
let current: ViewId = "home";
let currentNotice: string | null = null;
let lastList: ListId = "home";
const listeners = new Set<Listener>();

export function getView(): ViewId {
  return current;
}

/** Messaggio della schermata attiva: un comando può averlo scritto prima che il riquadro fosse disegnato. */
export function getNotice(): string | null {
  return currentNotice;
}

/** Elenco da cui si è arrivati allo strumento, per tornare indietro. */
export function getLastList(): ListId {
  return lastList;
}

/** @param notice messaggio da mostrare sopra lo strumento, per i comandi del clic destro che non hanno potuto lavorare */
export function setView(view: ViewId, notice: string | null = null): void {
  if (isList(view)) lastList = view;
  current = view;
  currentNotice = notice;
  listeners.forEach((l) => l(view, notice));
}

export function subscribeView(l: Listener): () => void {
  listeners.add(l);
  return () => listeners.delete(l);
}

/**
 * Tutte le versioni stanno sullo stesso sito e condividono l'archivio. I dati della DEV vanno tenuti separati;
 * la BETA prende il posto della pubblica e ne eredita preferiti e opzioni.
 */
const storagePrefix = BUILD.channel === "dev" ? "esk-dev" : "esk";

export function read(key: string): unknown {
  try {
    return JSON.parse(localStorage.getItem(`${storagePrefix}.${key}`) ?? "null");
  } catch {
    return null;
  }
}

export function write(key: string, value: unknown): void {
  try {
    localStorage.setItem(`${storagePrefix}.${key}`, JSON.stringify(value));
  } catch {
    /* archiviazione non disponibile: si ignora */
  }
}

/** Opzioni dell'ultimo utilizzo, come "Ultime" in ESK desktop. Restano nel browser dell'utente. */
export function loadOptions<T>(tool: ToolId, defaults: T): T {
  const saved = read(`options.${tool}`);
  return saved ? { ...defaults, ...saved } : defaults;
}

export function saveOptions<T>(tool: ToolId, options: T): void {
  write(`options.${tool}`, options);
}

/**
 * Preferiti e ultimi strumenti usati. Si rileggono a ogni richiesta, perché un'altra cartella di lavoro
 * aperta ha il suo riquadro ma lo stesso archivio.
 */
function loadTools(key: "favorites" | "recents"): ToolId[] {
  const saved = read(key);
  return Array.isArray(saved) ? saved : [];
}

export const loadFavorites = () => loadTools("favorites");
export const loadRecents = () => loadTools("recents");

/** Aggiunge lo strumento in fondo ai preferiti, o lo toglie. */
export function toggleFavorite(tool: ToolId): void {
  const list = loadFavorites();
  write("favorites", list.includes(tool) ? list.filter((x) => x !== tool) : [...list, tool]);
}

/** Da chiamare quando uno strumento viene eseguito: lo porta in cima agli ultimi usati. */
export function markUsed(tool: ToolId): void {
  write("recents", [tool, ...loadRecents().filter((x) => x !== tool)]);
}

export function clearRecents(): void {
  write("recents", []);
}
