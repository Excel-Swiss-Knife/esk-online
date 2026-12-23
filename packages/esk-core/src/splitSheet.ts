/**
 * Dividi foglio — porting di frmSplitSheetToFiles (ESK 26.1.0).
 *
 * Qui si decide solo quali righe e colonne dell'intervallo finiscono in ogni parte. Le parti
 * diventano fogli (copiando le celle con Office.js) o file (vedi xlsx.ts).
 * "Linea" è una riga se si divide per righe, una colonna se si divide per colonne.
 */
import type { Cell } from "./cells";

export type SplitAxis = "rows" | "columns";

export interface ValueGroup {
  /** Chiave di confronto: come il filtro automatico, non distingue maiuscole e minuscole. */
  key: string;
  /** Valore come si vede nella prima cella del gruppo; vuoto per le celle vuote. */
  label: string;
  lines: number[];
}

export interface SplitPiece {
  /** Valore del gruppo; assente quando si divide ogni N linee. */
  label?: string;
  rows: number[];
  cols: number[];
}

/** Indici delle linee visibili. */
export function visibleIndexes(count: number, isHidden: (i: number) => boolean): number[] {
  return Array.from({ length: count }, (_, i) => i).filter((i) => !isHidden(i));
}

/**
 * Raggruppa le linee visibili dopo le intestazioni in base al valore. Ordine: numeri e date
 * crescenti, poi testi in ordine alfabetico, infine le celle vuote.
 */
export function groupByValue(cells: Cell[], visible: number[], headers: number): ValueGroup[] {
  const groups = new Map<string, ValueGroup & { first: Cell }>();
  for (const i of visible) {
    if (i < headers) continue;
    const cell = cells[i];
    const key = cell.text.toLowerCase();
    const g = groups.get(key);
    if (g) g.lines.push(i);
    else groups.set(key, { key, label: cell.text, lines: [i], first: cell });
  }
  const rank = (c: Cell) => (c.isEmpty || c.text === "" ? 2 : c.isNumber ? 0 : 1);
  return [...groups.values()]
    .sort((a, b) => {
      const byType = rank(a.first) - rank(b.first);
      if (byType) return byType;
      if (a.first.isNumber && b.first.isNumber) return (a.first.value as number) - (b.first.value as number);
      return a.label.localeCompare(b.label, "it", { numeric: true });
    })
    .map(({ key, label, lines }) => ({ key, label, lines }));
}

interface PieceContext {
  axis: SplitAxis;
  /** Linee di intestazione, ripetute in ogni parte. */
  headers: number;
  visibleRows: number[];
  visibleCols: number[];
}

function toPiece(ctx: PieceContext, lines: number[], cross: number[], label?: string): SplitPiece {
  const along = ctx.axis === "rows" ? ctx.visibleRows : ctx.visibleCols;
  const all = [...along.filter((i) => i < ctx.headers), ...lines];
  return { label, ...(ctx.axis === "rows" ? { rows: all, cols: cross } : { rows: cross, cols: all }) };
}

/** Una parte per ogni valore. Con dropKey si toglie dal risultato la colonna (o riga) usata per dividere. */
export function piecesByValue(ctx: PieceContext, groups: ValueGroup[], key: number, dropKey: boolean): SplitPiece[] {
  const cross = (ctx.axis === "rows" ? ctx.visibleCols : ctx.visibleRows).filter((i) => !dropKey || i !== key);
  if (!cross.length) return [];
  return groups.map((g) => toPiece(ctx, g.lines, cross, g.label));
}

/** Una parte ogni N linee visibili. */
export function piecesByStep(ctx: PieceContext, step: number): SplitPiece[] {
  const along = (ctx.axis === "rows" ? ctx.visibleRows : ctx.visibleCols).filter((i) => i >= ctx.headers);
  const cross = ctx.axis === "rows" ? ctx.visibleCols : ctx.visibleRows;
  const out: SplitPiece[] = [];
  for (let i = 0; cross.length && i < along.length; i += step) out.push(toPiece(ctx, along.slice(i, i + step), cross));
  return out;
}

export interface Run {
  src: number;
  dst: number;
  count: number;
}

/**
 * Accoppia le linee di partenza con quelle di arrivo e unisce le coppie consecutive, così ogni
 * blocco contiguo si copia con una sola chiamata.
 * @param dst posizioni di arrivo; se mancano sono 0, 1, 2…
 */
export function pairRuns(src: number[], dst?: number[]): Run[] {
  const runs: Run[] = [];
  src.forEach((s, i) => {
    const d = dst ? dst[i] : i;
    const last = runs[runs.length - 1];
    if (last && last.src + last.count === s && last.dst + last.count === d) last.count++;
    else runs.push({ src: s, dst: d, count: 1 });
  });
  return runs;
}
