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
  | "randomText"
  | "ifError"
  | "replaceResult"
  | "splitSheet"
  | "unpivot"
  | "sql"
  | "copyAs"
  | "sheetIndex"
  | "addSheets"
  | "sortSheets"
  | "showSheets";

export type Category = "text" | "numbers" | "rows" | "cells" | "sheets" | "exchange";

/** Elenco completo, di una sola categoria, dei soli preferiti o delle sole Ricette. */
export type ListId = "home" | "favorites" | "recipes" | `category-${Category}`;

/** Schermata del riquadro: un elenco, le informazioni sul programma o uno strumento. */
export type ViewId = ListId | OtherView | ToolId;

/** Schermate che non sono né elenchi né strumenti: informazioni, avvio di una registrazione, uso e modifica di una Ricetta. */
const OTHER_VIEWS = ["info", "record", "recipe", "recipeEdit"] as const;
type OtherView = (typeof OTHER_VIEWS)[number];

export function isList(view: ViewId): view is ListId {
  return view === "home" || view === "favorites" || view === "recipes" || view.startsWith("category-");
}

export function isTool(view: ViewId): view is ToolId {
  return !isList(view) && !(OTHER_VIEWS as readonly string[]).includes(view);
}

/** Messaggio sopra una schermata; `details` c'è solo per gli errori imprevisti ed è il testo da copiare per segnalarli. */
export interface Notice {
  text: string;
  details?: string;
}

type Listener = (view: ViewId, notice: Notice | null) => void;
let current: ViewId = "home";
let currentNotice: Notice | null = null;
let lastList: ListId = "home";
const listeners = new Set<Listener>();

export function getView(): ViewId {
  return current;
}

/** Messaggio della schermata attiva: un comando può averlo scritto prima che il riquadro fosse disegnato. */
export function getNotice(): Notice | null {
  return currentNotice;
}

/** Elenco da cui si è arrivati allo strumento, per tornare indietro. */
export function getLastList(): ListId {
  return lastList;
}

/** Da dove si gestiscono le Ricette: il loro elenco, se si è arrivati da lì, altrimenti quello completo. */
export const recipesHome = (): ListId => (lastList === "recipes" ? "recipes" : "home");

/** @param notice messaggio da mostrare sopra lo strumento, per i comandi del clic destro che non hanno potuto lavorare */
export function setView(view: ViewId, notice: Notice | null = null): void {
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

/** Restituisce false se l'archiviazione non è disponibile o è piena. */
export function write(key: string, value: unknown): boolean {
  try {
    localStorage.setItem(`${storagePrefix}.${key}`, JSON.stringify(value));
    return true;
  } catch {
    return false;
  }
}

/** Opzioni di un passaggio di una Ricetta che si sta modificando: prendono il posto di quelle dell'ultimo utilizzo. */
let editedOptions: { tool: ToolId; options: object } | null = null;

export function editOptions(tool: ToolId, options: object): void {
  editedOptions = { tool, options };
}

/** Le opzioni come sono ora nella maschera; poi le maschere tornano a quelle dell'ultimo utilizzo. */
export const getEditedOptions = () => editedOptions?.options;
export function stopEditingOptions(): void {
  editedOptions = null;
}

/** Opzioni dell'ultimo utilizzo, come "Ultime" in ESK desktop. Restano nel browser dell'utente. */
export function loadOptions<T>(tool: ToolId, defaults: T): T {
  const saved = editedOptions?.tool === tool ? editedOptions.options : read(`options.${tool}`);
  return saved ? { ...defaults, ...saved } : defaults;
}

export function saveOptions<T>(tool: ToolId, options: T): void {
  if (editedOptions?.tool === tool) editedOptions = { tool, options: options as object };
  else write(`options.${tool}`, options);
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
