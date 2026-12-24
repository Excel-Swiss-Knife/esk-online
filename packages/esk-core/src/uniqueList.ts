/** Elenco univoco — porting di frmUniqueList (ESK 26.1.0). */
import { looksNumeric, readCell, type Grid } from "./cells";
import type { CellValue } from "./types";

export interface UniqueListOptions {
  ignoreCase: boolean;
  types: "all" | "numbers" | "text";
  sort: "none" | "asc" | "desc";
}

export interface UniqueItem {
  value: CellValue;
  /** Formato della cella di origine, per i numeri e le date. */
  numberFormat?: string;
}

function sortKey(v: CellValue): { n?: number; s: string } {
  if (typeof v === "number") return { n: v, s: "" };
  const s = String(v);
  // Come xlSortTextAsNumbers: i numeri scritti come testo si ordinano tra i numeri
  const n = looksNumeric(s) ? Number(s.trim().replace(",", ".")) : NaN;
  return Number.isNaN(n) ? { s } : { n, s };
}

/** Valori distinti, nell'ordine in cui si incontrano riga per riga. Il numero 1 e il testo "1" sono uguali, come in VBA. */
export function uniqueList(grid: Grid, o: UniqueListOptions): UniqueItem[] {
  const found = new Map<string, UniqueItem>();
  for (let r = 0; r < grid.values.length; r++) {
    for (let c = 0; c < grid.values[r].length; c++) {
      if (grid.errors?.[r]?.[c] || grid.hidden?.(r, c)) continue;
      const v = grid.values[r][c];
      if (v === "" || (o.types === "numbers" && typeof v !== "number") || (o.types === "text" && typeof v !== "string")) continue;
      const { text, isDate } = readCell(grid, r, c);
      // Due orari diversi possono apparire uguali nel foglio: per le date conta il valore
      const key = isDate ? `data:${v}` : o.ignoreCase ? text.toLocaleLowerCase("it") : text;
      if (found.has(key)) continue;
      const format = grid.numberFormats?.[r]?.[c];
      found.set(key, isDate || (typeof v === "number" && typeof format === "string" && format !== "General") ? { value: v, numberFormat: String(format) } : { value: v });
    }
  }
  const items = [...found.values()];
  if (o.sort === "none") return items;
  const collator = new Intl.Collator("it");
  const sign = o.sort === "asc" ? 1 : -1;
  return items
    .map((item) => ({ item, k: sortKey(item.value) }))
    .sort(({ k: a }, { k: b }) => sign * (a.n !== undefined && b.n !== undefined ? a.n - b.n : a.n !== undefined ? -1 : b.n !== undefined ? 1 : collator.compare(a.s, b.s)))
    .map((x) => x.item);
}
