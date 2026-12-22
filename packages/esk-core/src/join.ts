/**
 * Concatena colonne e Concatena righe — porting di frmJoinColumns e frmJoinRows (ESK 26.1.0).
 * I due strumenti sono la stessa operazione su assi diversi: qui una "linea" è una riga del
 * foglio per Concatena colonne e una colonna per Concatena righe.
 */
import { asText, readCell, type Grid } from "./cells";
import { resolveSpecialTokens } from "./splitColumn";
import type { CellWrite } from "./types";

export type JoinAxis = "columns" | "rows";

export interface JoinOptions {
  axis: JoinAxis;
  /** Con i segnaposto {sp}, {TAB}, {CRLF}. */
  delimiter: string;
  ignoreEmpty: boolean;
  /** Cosa fare di righe o colonne originali dopo l'unione. */
  originals: "clear" | "delete" | "nothing";
  inPlace: boolean;
}

export interface JoinPlan {
  /** Testi uniti, con l'indice della linea a cui appartengono. Le linee nascoste non compaiono. */
  results: Array<{ line: number; text: string }>;
  /** Celle originali da svuotare, relative all'intervallo. */
  clear: CellWrite[];
  /** Indici delle colonne (o righe) da eliminare, relativi all'intervallo, crescenti. */
  remove: number[];
}

/** Excel non accetta più di 32.767 caratteri in una cella. */
export const MAX_CELL_CHARS = 32767;

export function planJoin(grid: Grid, o: JoinOptions): JoinPlan {
  const delim = resolveSpecialTokens(o.delimiter);
  const rows = grid.values.length;
  const cols = grid.values[0]?.length ?? 0;
  const byCols = o.axis === "columns";
  const lines = byCols ? rows : cols;
  const items = byCols ? cols : rows;
  const at = (line: number, item: number): [number, number] => (byCols ? [line, item] : [item, line]);
  const plan: JoinPlan = { results: [], clear: [], remove: [] };
  const usedItems = new Set<number>();

  for (let line = 0; line < lines; line++) {
    const parts: string[] = [];
    let visible = false;
    for (let item = 0; item < items; item++) {
      const [r, c] = at(line, item);
      if (grid.hidden?.(r, c)) continue;
      visible = true;
      usedItems.add(item);
      const text = grid.errors?.[r]?.[c] ? (grid.text?.[r]?.[c] ?? String(grid.values[r][c])) : readCell(grid, r, c).text;
      if (text !== "" || !o.ignoreEmpty) parts.push(text);
      if (o.originals === "clear" && grid.values[r][c] !== "" && !(o.inPlace && item === 0)) {
        plan.clear.push({ row: r, col: c, value: "" });
      }
    }
    if (visible) plan.results.push({ line, text: parts.join(delim) });
  }
  if (o.originals === "delete") {
    // Le colonne (righe) nascoste non sono state unite, quindi non si eliminano
    plan.remove = [...usedItems].filter((i) => !(o.inPlace && i === 0)).sort((a, b) => a - b);
  }
  return plan;
}

export function joinTooLong(plan: JoinPlan): boolean {
  return plan.results.some((r) => r.text.length > MAX_CELL_CHARS);
}

/** Scritture del risultato, relative alla prima cella di destinazione. */
export function joinWrites(plan: JoinPlan, axis: JoinAxis): CellWrite[] {
  return plan.results.map(({ line, text }) => ({
    row: axis === "columns" ? line : 0,
    col: axis === "columns" ? 0 : line,
    value: asText(text),
  }));
}
