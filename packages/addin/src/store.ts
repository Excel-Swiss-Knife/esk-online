/** Stato minimo condiviso tra i comandi del ribbon e il task pane (stesso runtime). */
export type ToolId = "trim" | "split" | "duplicates";

type Listener = (tool: ToolId) => void;
let current: ToolId = "trim";
const listeners = new Set<Listener>();

export function getTool(): ToolId {
  return current;
}

export function setTool(tool: ToolId): void {
  current = tool;
  listeners.forEach((l) => l(tool));
}

export function subscribeTool(l: Listener): () => void {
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
