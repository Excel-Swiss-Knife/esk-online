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
  | "duplicates"
  | "copyVisible"
  | "splitSheet"
  | "sheetIndex";

/** Schermata del riquadro: l'elenco degli strumenti o uno strumento. */
export type ViewId = "home" | ToolId;

type Listener = (view: ViewId) => void;
let current: ViewId = "home";
const listeners = new Set<Listener>();

export function getView(): ViewId {
  return current;
}

export function setView(view: ViewId): void {
  current = view;
  listeners.forEach((l) => l(view));
}

export function subscribeView(l: Listener): () => void {
  listeners.add(l);
  return () => listeners.delete(l);
}

/** Opzioni dell'ultimo utilizzo, come "Ultime" in ESK desktop. Restano nel browser dell'utente. */
export function loadOptions<T>(tool: ToolId, defaults: T): T {
  try {
    const raw = localStorage.getItem(`esk.options.${tool}`);
    return raw ? { ...defaults, ...JSON.parse(raw) } : defaults;
  } catch {
    return defaults;
  }
}

export function saveOptions<T>(tool: ToolId, options: T): void {
  try {
    localStorage.setItem(`esk.options.${tool}`, JSON.stringify(options));
  } catch {
    /* archiviazione non disponibile: si ignora */
  }
}
