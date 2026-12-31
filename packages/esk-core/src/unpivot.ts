/** Unpivot, trasponi colonne in righe — porting di frmAdvancedPivot (ESK 27.0.0). */
import { readCell, type Grid } from "./cells";
import type { PreviewTable } from "./preview";
import { isEmpty, type CellValue } from "./types";

export interface UnpivotOptions {
  /** Colonne a sinistra che si ripetono su ogni riga. */
  fixedCols: number;
  /** Righe di intestazione delle variabili (ad esempio 2: anno e mese). */
  headerRows: number;
  excludeEmpty: boolean;
  /** Nelle intestazioni su più righe, la cella vuota prende il valore di quella alla sua sinistra: serve con le celle unite. */
  fillHeaders: boolean;
  order: "rows" | "columns" | "sorted";
  /** Nomi delle colonne con le intestazioni trasposte, una per riga di intestazione. */
  variableNames: string[];
  valueName: string;
}

export interface UnpivotCell {
  value: CellValue;
  /** Come appare nel foglio. */
  text: string;
  numberFormat?: string;
  error?: boolean;
}

export interface UnpivotResult {
  header: string[];
  rows: UnpivotCell[][];
  /** Righe tolte perché senza dato. */
  excluded: number;
}

const blank: UnpivotCell = { value: "", text: "" };

/** Quante colonne fisse e quante righe di intestazione sembrano esserci. */
export function guessUnpivotShape(grid: Grid): { fixedCols: number; headerRows: number } {
  const rows = grid.values.length;
  const cols = grid.values[0]?.length ?? 0;
  const maxFixed = Math.max(0, cols - 1);

  // Celle vuote nell'angolo in alto a sinistra, come in ESK desktop
  let headerRows = 1;
  while (headerRows < rows - 1 && isEmpty(grid.values[headerRows - 1][0])) headerRows++;
  let fixedCols = 0;
  while (fixedCols < maxFixed && isEmpty(grid.values[0][fixedCols])) fixedCols++;
  // Se la prima colonna è tutta vuota l'intervallo non ha intestazioni su più righe
  if (headerRows === rows - 1 && isEmpty(grid.values[headerRows]?.[0])) headerRows = 1;
  if (fixedCols) return { fixedCols, headerRows };

  // Altrimenti sono fisse le prime colonne che non contengono solo numeri
  const numeric = (c: number) => {
    let found = false;
    for (let r = headerRows; r < rows; r++) {
      const cell = readCell(grid, r, c);
      if (cell.isEmpty || grid.errors?.[r]?.[c]) continue;
      if (!cell.isNumber || cell.isDate) return false;
      found = true;
    }
    return found;
  };
  while (fixedCols < cols && !numeric(fixedCols)) fixedCols++;
  return { fixedCols: fixedCols === 0 || fixedCols === cols ? Math.min(1, maxFixed) : fixedCols, headerRows };
}

/** Un numero o una data mostrati come #### perché la colonna è stretta. */
const isHashes = (s: string) => /^#+$/.test(s);

function take(grid: Grid, r: number, c: number): UnpivotCell {
  const cell = readCell(grid, r, c);
  if (cell.isEmpty) return blank;
  const shown = grid.text?.[r]?.[c];
  const format = grid.numberFormats?.[r]?.[c];
  return {
    value: cell.value,
    text: shown && !isHashes(shown) ? shown : cell.text,
    ...(typeof format === "string" && format !== "General" ? { numberFormat: format } : {}),
    ...(grid.errors?.[r]?.[c] ? { error: true } : {}),
  };
}

function compareCells(a: UnpivotCell, b: UnpivotCell, collator: Intl.Collator): number {
  // Come l'ordinamento di Excel: numeri, testi, valori logici, vuote
  const rank = (x: UnpivotCell) => (isEmpty(x.value) ? 3 : typeof x.value === "number" ? 0 : typeof x.value === "string" ? 1 : 2);
  const d = rank(a) - rank(b);
  if (d) return d;
  return typeof a.value === "number" ? a.value - (b.value as number) : collator.compare(String(a.value), String(b.value));
}

/** Righe del risultato senza escludere quelle vuote. */
export const unpivotSize = (rows: number, cols: number, o: Pick<UnpivotOptions, "fixedCols" | "headerRows">): number =>
  Math.max(0, rows - o.headerRows) * Math.max(0, cols - o.fixedCols);

export function unpivot(grid: Grid, o: UnpivotOptions): UnpivotResult {
  const total = grid.values[0]?.length ?? 0;
  const { fixedCols, headerRows } = o;

  const fixedNames = Array.from({ length: fixedCols }, (_, c) => take(grid, headerRows - 1, c).text);
  const header = [...fixedNames, ...Array.from({ length: headerRows }, (_, i) => o.variableNames[i] ?? ""), o.valueName];

  const variables: { col: number; heads: UnpivotCell[] }[] = [];
  let previous: UnpivotCell[] = [];
  for (let col = fixedCols; col < total; col++) {
    const heads = Array.from({ length: headerRows }, (_, r) => take(grid, r, col));
    if (o.fillHeaders) {
      // Una nuova intestazione in alto apre un nuovo gruppo: sotto non si eredita più nulla. L'ultima riga non si completa mai.
      for (let r = 0; r < headerRows - 1 && isEmpty(heads[r].value); r++) heads[r] = previous[r] ?? blank;
    }
    previous = heads;
    if (!grid.hidden || !isHiddenCol(grid, col)) variables.push({ col, heads });
  }

  const lines: number[] = [];
  for (let r = headerRows; r < grid.values.length; r++) if (!grid.hidden || !isHiddenRow(grid, r)) lines.push(r);
  const fixed = new Map(lines.map((r) => [r, Array.from({ length: fixedCols }, (_, c) => take(grid, r, c))]));

  const rows: UnpivotCell[][] = [];
  let excluded = 0;
  const add = (r: number, v: (typeof variables)[number]) => {
    const value = take(grid, r, v.col);
    if (o.excludeEmpty && isEmpty(value.value)) excluded++;
    else rows.push([...fixed.get(r)!, ...v.heads, value]);
  };
  if (o.order === "columns") for (const v of variables) for (const r of lines) add(r, v);
  else for (const r of lines) for (const v of variables) add(r, v);

  if (o.order === "sorted") {
    const collator = new Intl.Collator("it", { sensitivity: "base" });
    const keys = fixedCols + headerRows;
    rows.sort((a, b) => {
      for (let i = 0; i < keys; i++) {
        const d = compareCells(a[i], b[i], collator);
        if (d) return d;
      }
      return 0;
    });
  }
  return { header, rows, excluded };
}

// hidden(r, c) è vera se è nascosta la riga oppure la colonna: una linea è nascosta se lo sono tutte le sue celle
const isHiddenRow = (grid: Grid, r: number) => grid.values[r].every((_, c) => grid.hidden!(r, c));
const isHiddenCol = (grid: Grid, c: number) => grid.values.every((_, r) => grid.hidden!(r, c));

const PREVIEW_ROWS = 50;
const PREVIEW_COLS = 12;

export function buildUnpivotPreview(result: UnpivotResult, fixedCols: number): PreviewTable {
  const last = result.header.length - 1;
  // Con tante colonne fisse si mostrano comunque le ultime, che sono il risultato
  const cols = result.header.map((_, i) => i).filter((i) => i > last - (PREVIEW_COLS - 1) || i === 0);
  const shown = result.rows.slice(0, PREVIEW_ROWS);
  return {
    columns: cols.map((i) => ({ label: result.header[i], ...(i >= fixedCols && i < last ? { kind: "key" as const } : {}) })),
    rows: shown.map((row, i) => ({ label: String(i + 2), cells: cols.map((c) => ({ parts: row[c].text ? [{ text: row[c].text.slice(0, 300) }] : [] })) })),
    more: result.rows.length - shown.length,
  };
}
