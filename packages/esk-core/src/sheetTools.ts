/** Ordina i fogli e Crea fogli da un elenco. */
import { cleanSheetName } from "./sheetNames";

/** Nomi in ordine alfabetico, senza distinguere maiuscole e minuscole e con i numeri in ordine: Foglio2 prima di Foglio10. */
export function sortSheetNames(names: string[], descending: boolean): string[] {
  const { compare } = new Intl.Collator("it", { numeric: true, sensitivity: "base" });
  return [...names].sort((a, b) => (descending ? compare(b, a) : compare(a, b)));
}

export interface SheetOrder {
  /** Tutti i nomi nel nuovo ordine. */
  names: string[];
  /** Spostamenti da fare uno dopo l'altro. */
  moves: { name: string; at: number }[];
}

/**
 * Nuovo ordine dei fogli compresi tra `first` e `last`; undefined se uno dei due non c'è.
 * @param fixed fogli che non si ordinano ("molto nascosti")
 */
export function planSheetOrder(names: string[], fixed: ReadonlySet<string>, first: string, last: string, descending: boolean): SheetOrder | undefined {
  const out = [...names];
  const ends = [names.indexOf(first), names.indexOf(last)].sort((a, b) => a - b);
  if (ends[0] < 0) return undefined;
  const moves: SheetOrder["moves"] = [];
  sortSheetNames(names.slice(ends[0], ends[1] + 1).filter((n) => !fixed.has(n)), descending).forEach((name, i) => {
    const at = ends[0] + i;
    if (out[at] === name) return;
    out.splice(at, 0, ...out.splice(out.indexOf(name), 1));
    moves.push({ name, at });
  });
  return { names: out, moves };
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
