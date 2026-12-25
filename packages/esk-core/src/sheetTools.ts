/** Ordina i fogli e Crea fogli da un elenco. */
import { cleanSheetName } from "./sheetNames";

/** Nomi in ordine alfabetico, senza distinguere maiuscole e minuscole e con i numeri in ordine: Foglio2 prima di Foglio10. */
export function sortSheetNames(names: string[], descending: boolean): string[] {
  const { compare } = new Intl.Collator("it", { numeric: true, sensitivity: "base" });
  return [...names].sort((a, b) => (descending ? compare(b, a) : compare(a, b)));
}

export interface NewSheetsPlan {
  create: string[];
  /** Nomi già usati da altri fogli della cartella. */
  existing: string[];
}

/** Un foglio per ogni valore distinto, con i caratteri non ammessi sostituiti da "_". */
export function planNewSheets(labels: string[], taken: Iterable<string>): NewSheetsPlan {
  const used = new Set([...taken].map((n) => n.toLowerCase()));
  const seen = new Set<string>();
  const plan: NewSheetsPlan = { create: [], existing: [] };
  for (const label of labels) {
    if (!label.trim()) continue;
    const name = cleanSheetName(label);
    const key = name.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    (used.has(key) ? plan.existing : plan.create).push(name);
  }
  return plan;
}
