/**
 * Gestione righe duplicate — porting di frmManageDuplicateRows (ESK 26.1.0).
 *
 * Il confronto è quello di VBA: valori delle colonne scelte uniti in una chiave testuale,
 * con distinzione tra maiuscole e minuscole; il numero 1 e il testo "1" sono uguali.
 * VBA confrontava ogni riga con tutte le successive (O(n²)); qui si usa una mappa, con lo
 * stesso risultato.
 */
import type { CellValue, Matrix } from "./types";

export type DuplicateAction = "highlight" | "clear" | "delete" | "nothing";

export interface DuplicateRowsOptions {
  /** Indici delle colonne da confrontare, relativi all'intervallo (da 0). */
  columns: number[];
  /** La prima riga è di intestazione e non viene confrontata. */
  hasHeader: boolean;
  /** Se > 0, agisce solo sui gruppi con almeno N righe duplicate oltre l'originale. */
  minDupes?: number;
}

export interface DuplicateGroup {
  /** Prima riga del gruppo (l'"originale"), indice relativo all'intervallo. */
  first: number;
  /** Righe duplicate successive. */
  dupes: number[];
  /** Il gruppo supera la soglia minima e va elaborato. */
  qualified: boolean;
}

export interface DuplicateRowsReport {
  /** Righe nell'intervallo, esclusa l'intestazione. */
  totalRows: number;
  /** Righe originali con duplicati (solo gruppi che superano la soglia). */
  rowsWithDupes: number;
  /** Righe duplicate in totale (tutti i gruppi). */
  totalDupeRows: number;
  /** Righe univoche: totale meno duplicate. */
  uniqueRows: number;
  /** Numero massimo di duplicati di una stessa riga (gruppi che superano la soglia). */
  maxDupes: number;
}

export interface DuplicateRowsResult {
  groups: DuplicateGroup[];
  report: DuplicateRowsReport;
}

const SEP = "\u0000§§§";

function keyPart(v: CellValue): string {
  return typeof v === "boolean" ? (v ? "VERO" : "FALSO") : String(v);
}

export function rowKey(row: CellValue[], columns: number[]): string {
  return columns.map((c) => SEP + keyPart(row[c] ?? "")).join("");
}

export function findDuplicateRows(values: Matrix, opts: DuplicateRowsOptions): DuplicateRowsResult {
  const start = opts.hasHeader ? 1 : 0;
  const min = opts.minDupes && opts.minDupes > 0 ? opts.minDupes : 0;
  const keys: Array<[number, string]> = [];
  for (let r = start; r < values.length; r++) keys.push([r, rowKey(values[r], opts.columns)]);
  return groupDuplicates(keys, Math.max(0, values.length - start), min);
}

/** Raggruppa gli elementi [indice, chiave] con la stessa chiave. Con min > 0 si agisce solo sui gruppi con almeno min duplicati. */
function groupDuplicates(keys: Array<[index: number, key: string]>, totalRows: number, min: number): DuplicateRowsResult {
  const byKey = new Map<string, number[]>();
  for (const [i, k] of keys) {
    const list = byKey.get(k);
    if (list) list.push(i);
    else byKey.set(k, [i]);
  }
  const groups: DuplicateGroup[] = [];
  for (const rows of byKey.values()) {
    if (rows.length < 2) continue;
    const [first, ...dupes] = rows;
    groups.push({ first, dupes, qualified: min === 0 || dupes.length >= min });
  }
  groups.sort((a, b) => a.first - b.first);

  const totalDupeRows = groups.reduce((n, g) => n + g.dupes.length, 0);
  const qualified = groups.filter((g) => g.qualified);
  return {
    groups,
    report: {
      totalRows,
      rowsWithDupes: qualified.length,
      totalDupeRows,
      uniqueRows: totalRows - totalDupeRows,
      maxDupes: qualified.reduce((m, g) => Math.max(m, g.dupes.length), 0),
    },
  };
}

export interface DuplicateCellsOptions {
  ignoreEmpty: boolean;
  minDupes?: number;
}

/**
 * Celle duplicate — porting di frmManageDuplicateCells (ESK 26.1.0). Nei gruppi ogni cella è indicata
 * dalla sua posizione riga per riga: riga × numero di colonne + colonna.
 * Come in VBA si distinguono maiuscole e minuscole, e anche il numero 1 dal testo "1".
 */
export function findDuplicateCells(values: Matrix, opts: DuplicateCellsOptions, errors?: Matrix<boolean>): DuplicateRowsResult {
  const cols = values[0]?.length ?? 0;
  const keys: Array<[number, string]> = [];
  values.forEach((row, r) =>
    row.forEach((v, c) => {
      if (errors?.[r]?.[c] || (opts.ignoreEmpty && v === "")) return;
      keys.push([r * cols + c, `${typeof v}:${v}`]);
    }),
  );
  return groupDuplicates(keys, values.length * cols, opts.minDupes ?? 0);
}

/** Righe su cui agire (cancellare o eliminare), in ordine crescente. */
export function rowsToProcess(result: DuplicateRowsResult, keepFirst: boolean): number[] {
  const rows: number[] = [];
  for (const g of result.groups) {
    if (!g.qualified) continue;
    if (!keepFirst) rows.push(g.first);
    rows.push(...g.dupes);
  }
  return rows.sort((a, b) => a - b);
}

/** Raggruppa indici ordinati in blocchi contigui [inizio, quantità], dal basso verso l'alto. */
export function contiguousBlocksDesc(sortedRows: number[]): Array<[start: number, count: number]> {
  const blocks: Array<[number, number]> = [];
  for (const r of sortedRows) {
    const last = blocks[blocks.length - 1];
    if (last && last[0] + last[1] === r) last[1]++;
    else blocks.push([r, 1]);
  }
  return blocks.reverse();
}

/** Colori "base" di ESK (Functions.bas → BaseColors), dalla tavolozza standard di Excel. */
export const BASE_COLORS = [
  "#FF0000", // 3
  "#00FF00", // 4
  "#FFFF00", // 6
  "#FF00FF", // 7
  "#00FFFF", // 8
  "#800000", // 9
  "#008000", // 10
  "#808000", // 12
  "#800080", // 13
  "#008080", // 14
  "#808080", // 16
  "#9999FF", // 17
  "#3366FF", // 23
];

/** Colore casuale con R, G, B tra 75 e 220, come in VBA (né troppo scuro né quasi bianco). */
export function randomColor(rnd: () => number = Math.random): string {
  const ch = () => (75 + Math.round(rnd() * (220 - 75))).toString(16).padStart(2, "0");
  return `#${ch()}${ch()}${ch()}`.toUpperCase();
}

/** Numeri pseudo-casuali sempre uguali a parità di seme (mulberry32): l'anteprima deve mostrare ciò che farà l'esecuzione. */
export function seededRandom(seed = 1): () => number {
  let a = seed;
  return () => {
    a = (a + 0x6d2b79f5) | 0;
    let x = Math.imul(a ^ (a >>> 15), 1 | a);
    x = (x + Math.imul(x ^ (x >>> 7), 61 | x)) ^ x;
    return ((x ^ (x >>> 14)) >>> 0) / 4294967296;
  };
}

export interface HighlightPlan {
  row: number;
  color: string;
}

/**
 * Colori da applicare. Con keepFirst ("Compresa la prima riga") si colora anche l'originale.
 * Con differentColors ogni gruppo ha il suo colore: prima i colori base, poi altri scelti a caso
 * ma uguali a ogni esecuzione.
 */
export function planHighlight(
  result: DuplicateRowsResult,
  opts: { keepFirst: boolean; differentColors: boolean; color: string; rnd?: () => number },
): HighlightPlan[] {
  const plan: HighlightPlan[] = [];
  const rnd = opts.rnd ?? seededRandom();
  let used = 0;
  for (const g of result.groups) {
    if (!g.qualified) continue;
    const color = !opts.differentColors
      ? opts.color
      : used < BASE_COLORS.length
        ? BASE_COLORS[used]
        : randomColor(rnd);
    used++;
    if (opts.keepFirst) plan.push({ row: g.first, color });
    for (const d of g.dupes) plan.push({ row: d, color });
  }
  return plan;
}
