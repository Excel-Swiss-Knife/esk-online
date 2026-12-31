/** Anteprime degli altri strumenti. Le regole comuni e la forma della tabella sono in preview.ts. */
import { columnLetter, rectText } from "./address";
import { readCell, valueToText, type Grid } from "./cells";
import { findDuplicateCells, planHighlight, rowsToProcess, type DuplicateAction, type DuplicateCellsOptions, type DuplicateRowsReport } from "./duplicates";
import { planEmptyCells, planFill, type EmptyCellsOptions, type FillOptions } from "./fill";
import type { JoinAxis, JoinPlan } from "./join";
import { planDeletions, type InsertOptions, type Insertion } from "./lines";
import { PREVIEW_COLS, PREVIEW_ROWS, compactParts, shownText, type PreviewCell, type PreviewColumn, type PreviewOrigin, type PreviewRow, type PreviewTable } from "./preview";
import type { Matrix } from "./types";
import type { LineAxis } from "./rearrange";
import type { Rect } from "./region";
import type { UniqueItem } from "./uniqueList";

const range = (n: number) => Array.from({ length: n }, (_, i) => i);
const cell = (text: string, more: Partial<PreviewCell> = {}): PreviewCell => ({ parts: compactParts([{ text }]), ...more });
const width = (grid: Grid) => grid.values[0]?.length ?? 0;

/** Indici da mostrare quando sono troppi: hanno la precedenza quelli che contano, sempre nell'ordine del foglio. */
function pick(total: number, important: ReadonlySet<number>, max: number): number[] {
  const first = [...important].filter((i) => i < total).sort((a, b) => a - b).slice(0, max);
  const shown = new Set(first);
  for (let i = 0; i < total && shown.size < max; i++) shown.add(i);
  return [...shown].sort((a, b) => a - b);
}

/** Parte di una griglia, con le celle nascoste rinumerate. */
export function sliceGrid(g: Grid, area: Rect): Grid {
  const cut = <T>(m: T[][] | undefined) => m?.slice(area.row, area.row + area.rows).map((row) => row.slice(area.col, area.col + area.cols));
  return {
    values: cut(g.values)!,
    formulas: cut(g.formulas),
    text: cut(g.text),
    numberFormats: cut(g.numberFormats),
    errors: cut(g.errors),
    filled: cut(g.filled),
    hidden: g.hidden && ((r, c) => g.hidden!(r + area.row, c + area.col)),
    decimalSeparator: g.decimalSeparator,
  };
}

/** Elenco semplice: nuovi fogli, valori distinti e simili. */
export function buildListPreview(columns: string[], items: string[][]): PreviewTable {
  const rows = items.slice(0, PREVIEW_ROWS).map((x, i): PreviewRow => ({ label: String(i + 1), cells: x.map((text) => cell(text)) }));
  return { columns: columns.map((label) => ({ label })), rows, more: items.length - rows.length };
}

/** Le righe del foglio con celle che cambiano, con le celle già come diventeranno. */
function buildSheetPreview(grid: Grid, changes: Map<number, PreviewCell>, origin: PreviewOrigin, context?: "above" | "left"): PreviewTable {
  const n = width(grid);
  const rows = new Set<number>();
  const cols = new Set<number>();
  for (const i of changes.keys()) {
    const r = Math.floor(i / n);
    const c = i % n;
    rows.add(r);
    cols.add(c);
    if (context === "above" && r) rows.add(r - 1);
    if (context === "left" && c) cols.add(c - 1);
  }
  const lines = [...rows].sort((a, b) => a - b);
  const shownCols = pick(n, cols, PREVIEW_COLS);
  const shown = lines.slice(0, PREVIEW_ROWS);
  return {
    columns: shownCols.map((c) => ({ label: columnLetter(origin.col + c) })),
    rows: shown.map((r, i) => ({
      label: String(origin.row + r + 1),
      groupStart: i > 0 && shown[i - 1] !== r - 1,
      cells: shownCols.map((c) => changes.get(r * n + c) ?? cell(shownText(grid, r, c))),
    })),
    more: lines.length - shown.length,
  };
}

/** Celle riempite (con il valore che prendono) o ripetizioni tolte. */
export function buildFillPreview(grid: Grid, o: FillOptions, origin: PreviewOrigin): { table: PreviewTable; changed: number } {
  const n = width(grid);
  const changes = new Map<number, PreviewCell>();
  const down = o.direction === "down";
  const step = down ? n : 1;
  /** Testo che ogni cella riempita prende dalla precedente visibile. */
  const taken = new Map<number, string>();
  const writes = planFill(grid, o);
  for (const w of writes) {
    const at = w.row * n + w.col;
    if (o.action === "unfill") {
      changes.set(at, { parts: compactParts([{ text: shownText(grid, w.row, w.col), mark: "removed" }]) });
      continue;
    }
    let from = at - step;
    while (grid.hidden?.(Math.floor(from / n), from % n)) from -= step;
    const text = taken.get(from) ?? shownText(grid, Math.floor(from / n), from % n);
    taken.set(at, text);
    changes.set(at, { parts: compactParts([{ text, mark: "added" }]) });
  }
  return { table: buildSheetPreview(grid, changes, origin, down ? "above" : "left"), changed: writes.length };
}

/** Celle che sembrano vuote e verranno svuotate, con il contenuto che non si vede. */
export function buildEmptyCellsPreview(grid: Grid, o: EmptyCellsOptions, origin: PreviewOrigin, ghostLabel: string): { table: PreviewTable; changed: number } {
  const typed = (r: number, c: number) => !!grid.filled?.[r]?.[c];
  const plan = planEmptyCells(grid, o, typed);
  // Le celle già vuote si riscrivono solo per sicurezza: elencarle confonderebbe
  const cells = plan.writes.filter((w) => grid.values[w.row][w.col] !== "" || readCell(grid, w.row, w.col).formula || typed(w.row, w.col));
  const rows = cells.slice(0, PREVIEW_ROWS).map(({ row, col }): PreviewRow => {
    const { formula, text } = readCell(grid, row, col);
    const before: PreviewCell = formula || text ? { parts: compactParts([{ text: formula ?? text, mark: "removed" }]) } : cell(ghostLabel);
    return { label: rectText({ row: origin.row + row, col: origin.col + col, rows: 1, cols: 1 }), cells: [before, cell("")] };
  });
  return { table: { columns: [{ label: "", kind: "before" }, { label: "", kind: "after" }], rows, more: cells.length - rows.length }, changed: plan.count };
}

export interface DuplicateCellsPreviewOptions extends DuplicateCellsOptions {
  action: Exclude<DuplicateAction, "delete">;
  keepFirst: boolean;
  differentColors: boolean;
  color: string;
}

/** Celle duplicate nel loro posto, colorate o svuotate; se non si fa nulla, l'elenco dei valori con il numero di duplicati. */
export function buildDuplicateCellsPreview(
  grid: Grid,
  o: DuplicateCellsPreviewOptions,
  origin: PreviewOrigin,
  labels: { value: string; count: string; empty: string },
): { table: PreviewTable; report: DuplicateRowsReport; affected: number } {
  const result = findDuplicateCells(grid.values, o, grid.errors);
  const n = width(grid);
  const textAt = (i: number) => shownText(grid, Math.floor(i / n), i % n);
  if (o.action === "nothing") {
    const groups = result.groups.filter((g) => g.qualified).sort((a, b) => b.dupes.length - a.dupes.length);
    return { table: buildListPreview([labels.value, labels.count], groups.map((g) => [textAt(g.first) || labels.empty, String(g.dupes.length)])), report: result.report, affected: 0 };
  }
  const changes = new Map<number, PreviewCell>(
    o.action === "highlight" ? planHighlight(result, o).map((h) => [h.row, cell(textAt(h.row), { fill: h.color })]) : rowsToProcess(result, o.keepFirst).map((i) => [i, cell(textAt(i), { state: "gone" })]),
  );
  return { table: buildSheetPreview(grid, changes, origin), report: result.report, affected: changes.size };
}

/** Valori distinti come si vedono nel foglio. */
export function buildUniqueListPreview(grid: Grid, items: UniqueItem[], label: string): PreviewTable {
  const key = (x: UniqueItem) => `${typeof x.value}:${x.value}`;
  const wanted = new Map(items.slice(0, PREVIEW_ROWS).map((x) => [key(x), ""]));
  let left = wanted.size;
  for (let r = 0; left && r < grid.values.length; r++) {
    for (let c = 0; left && c < grid.values[r].length; c++) {
      const k = key({ value: grid.values[r][c] });
      if (wanted.get(k) !== "") continue;
      wanted.set(k, shownText(grid, r, c));
      left--;
    }
  }
  const table = buildListPreview([label], items.slice(0, PREVIEW_ROWS).map((x) => [wanted.get(key(x))!]));
  return { ...table, more: items.length - table.rows.length };
}

/** Prime righe dei numeri casuali; `numbers` può contenere solo quelle. */
export function buildRandomFillPreview(grid: Grid, numbers: Matrix<number>, decimals: number, totalRows: number, origin: PreviewOrigin): FillPreview {
  return buildTextFillPreview(grid, numbers.map((line) => line.map((n) => valueToText(Number(n.toFixed(decimals)), grid.decimalSeparator))), totalRows, origin);
}

export interface FillPreview {
  table: PreviewTable;
  /** Celle già piene che verranno sostituite. */
  overwritten: number;
}

/** Prime righe di un intervallo da riempire tutto; `texts` può contenere solo quelle. */
export function buildTextFillPreview(grid: Grid, texts: Matrix<string>, totalRows: number, origin: PreviewOrigin): FillPreview {
  const cols = range(Math.min(width(grid), PREVIEW_COLS));
  const skip = (r: number, c: number) => !!grid.hidden?.(r, c);
  let overwritten = 0;
  grid.values.forEach((row, r) => row.forEach((v, c) => (v !== "" || readCell(grid, r, c).formula) && !skip(r, c) && overwritten++));
  const rows = texts.slice(0, Math.min(PREVIEW_ROWS, grid.values.length)).map((line, r): PreviewRow => ({
    label: String(origin.row + r + 1),
    cells: cols.map((c) =>
      skip(r, c) ? cell(shownText(grid, r, c)) : cell(line[c], { state: grid.values[r][c] === "" ? "new" : "overwritten" }),
    ),
  }));
  return { table: { columns: cols.map((c) => ({ label: columnLetter(origin.col + c) })), rows, more: totalRows - rows.length }, overwritten };
}

/** Risultato di Concatena accanto alle celle di partenza. Ogni riga dell'anteprima è una linea da unire. */
export function buildJoinPreview(grid: Grid, plan: JoinPlan, o: { axis: JoinAxis; inPlace: boolean }, origin: PreviewOrigin, resultLabel: string): PreviewTable {
  const byCols = o.axis === "columns";
  const items = range(Math.min(byCols ? width(grid) : grid.values.length, PREVIEW_COLS - 1));
  const removed = new Set(plan.remove);
  const cleared = new Set(plan.clear.map((w) => `${w.row},${w.col}`));
  const itemLabel = (i: number) => (byCols ? columnLetter(origin.col + i) : String(origin.row + i + 1));
  const lineLabel = (i: number) => (byCols ? String(origin.row + i + 1) : columnLetter(origin.col + i));
  const rows = plan.results.slice(0, PREVIEW_ROWS).map(({ line, text }): PreviewRow => ({
    label: lineLabel(line),
    cells: [
      cell(text, { state: "new" }),
      ...items.map((i) => {
        const [r, c] = byCols ? [line, i] : [i, line];
        const gone = removed.has(i) || cleared.has(`${r},${c}`) || (o.inPlace && i === 0);
        return cell(shownText(grid, r, c), gone ? { state: "gone" } : {});
      }),
    ],
  }));
  return {
    columns: [{ label: resultLabel }, ...items.map((i): PreviewColumn => ({ label: itemLabel(i), ...(removed.has(i) ? { removed: true } : {}) }))],
    rows,
    more: plan.results.length - rows.length,
  };
}

export interface LineDeletionOptions {
  emptyRows: boolean;
  emptyCols: boolean;
  nullFormulas: boolean;
  hiddenRows: boolean;
  hiddenCols: boolean;
  firstRows: number;
  firstCols: number;
}

/**
 * Righe e colonne che Elimina righe/colonne toglierebbe, come indici del foglio.
 * @param grid il foglio da A1 all'ultima cella usata
 * @param span intervallo scelto
 * @returns undefined se tutte le celle lette sono nascoste e non si può sapere che cosa resta
 */
export function planLineDeletions(grid: Grid, span: Rect, o: LineDeletionOptions): { rows: number[]; cols: number[] } | undefined {
  const rowsWithData = new Set<number>();
  const colsWithData = new Set<number>();
  const visibleRows = new Set<number>();
  const visibleCols = new Set<number>();
  grid.values.forEach((row, r) =>
    row.forEach((v, c) => {
      if ((o.nullFormulas ? v : (grid.formulas?.[r]?.[c] ?? v)) !== "") {
        rowsWithData.add(r);
        colsWithData.add(c);
      }
      if (!grid.hidden?.(r, c)) {
        visibleRows.add(r);
        visibleCols.add(c);
      }
    }),
  );
  if ((o.hiddenRows || o.hiddenCols) && !visibleRows.size) return undefined;
  const inSpan = (start: number, count: number, total: number) => range(total).filter((i) => i >= start && i < start + count);
  const rows = inSpan(span.row, span.rows, grid.values.length).filter((r) => (o.emptyRows && !rowsWithData.has(r)) || (o.hiddenRows && !visibleRows.has(r)));
  const cols = inSpan(span.col, span.cols, width(grid)).filter((c) => (o.emptyCols && !colsWithData.has(c)) || (o.hiddenCols && !visibleCols.has(c)));
  return { rows: planDeletions(rows, o.firstRows), cols: planDeletions(cols, o.firstCols) };
}

/** Righe e colonne da eliminare barrate, con quelle vicine per riconoscere il punto. Gli indici sono relativi alla griglia. */
export function buildDeletionPreview(grid: Grid, rows: number[], cols: number[], origin: PreviewOrigin): PreviewTable {
  const total = grid.values.length;
  const goneRows = new Set(rows);
  const goneCols = new Set(cols);
  const near = new Set<number>();
  for (const r of rows) for (const x of [r - 1, r, r + 1]) if (x >= 0 && x < total) near.add(x);
  // Se spariscono solo colonne bastano le prime righe
  const lines = rows.length ? [...near].sort((a, b) => a - b).slice(0, PREVIEW_ROWS) : range(Math.min(total, 10));
  const shownCols = pick(width(grid), goneCols, PREVIEW_COLS);
  const seen = lines.filter((r) => goneRows.has(r)).length;
  return {
    columns: shownCols.map((c) => ({ label: columnLetter(origin.col + c), ...(goneCols.has(c) ? { removed: true } : {}) })),
    rows: lines.map((r, i) => ({
      label: String(origin.row + r + 1),
      groupStart: i > 0 && lines[i - 1] !== r - 1,
      removed: goneRows.has(r),
      cells: shownCols.map((c) => cell(shownText(grid, r, c), goneCols.has(c) ? { state: "gone" } : {})),
    })),
    more: rows.length - seen,
  };
}

/**
 * Tabella con le righe (o colonne) inserite.
 * @param grid righe = linee: per le colonne va passata la griglia trasposta
 * @param sums campi con i subtotali
 * @param totalLabel etichetta del subtotale di un blocco
 */
export function buildInsertPreview(grid: Grid, plan: Insertion[], sums: number[], o: Pick<InsertOptions, "extra">, axis: LineAxis, origin: PreviewOrigin, totalLabel: (x: Insertion) => string): PreviewTable {
  const byRows = axis === "rows";
  const maxLines = byRows ? PREVIEW_ROWS : PREVIEW_COLS;
  const fields = pick(width(grid), new Set(byRows ? [0, ...sums] : []), byRows ? PREVIEW_COLS : PREVIEW_ROWS);
  const isSum = new Set(sums);
  const after = new Map(plan.map((x) => [x.after, x]));

  const subtotal = (x: Insertion, f: number): string => {
    let sum = 0;
    for (let r = x.from; r <= x.after; r++) {
      // Il risultato di SUBTOTALE dipende da filtri, errori e altri subtotali: in quei casi non lo si anticipa
      if (grid.errors?.[r]?.[f] || grid.hidden?.(r, f) || /\b(SUBTOTAL|AGGREGATE)\(/i.test(readCell(grid, r, f).formula ?? "")) return "Σ";
      const v = grid.values[r][f];
      if (typeof v === "number") sum += v;
    }
    return valueToText(Number(sum.toPrecision(15)), grid.decimalSeparator);
  };
  const inserted = (x: Insertion, k: number): PreviewCell[] =>
    fields.map((f) => {
      let text = "";
      // Una formula ripetuta si adatta alla nuova riga e può dare un altro risultato
      if (o.extra === "fill") text = readCell(grid, x.after, f).formula ? "=…" : shownText(grid, x.after, f);
      else if (o.extra === "subtotal" && k === 0) text = f === 0 ? totalLabel(x) : isSum.has(f) ? subtotal(x, f) : "";
      return cell(text, { state: "new" });
    });

  const lines: { isNew: boolean; cells: PreviewCell[] }[] = [];
  for (let i = 0; i < grid.values.length && lines.length < maxLines; i++) {
    lines.push({ isNew: false, cells: fields.map((f) => cell(shownText(grid, i, f))) });
    const x = after.get(i);
    for (let k = 0; x && k < x.count && lines.length < maxLines; k++) lines.push({ isNew: true, cells: inserted(x, k) });
  }
  const total = grid.values.length + plan.reduce((n, x) => n + x.count, 0);
  if (byRows) {
    return {
      columns: fields.map((f) => ({ label: columnLetter(origin.col + f) })),
      rows: lines.map((x, i) => ({ label: String(origin.row + i + 1), cells: x.cells })),
      more: total - lines.length,
    };
  }
  return {
    columns: lines.map((x, i) => ({ label: columnLetter(origin.col + i), ...(x.isNew ? { kind: "new" as const } : {}) })),
    rows: fields.map((f, i) => ({ label: String(origin.row + f + 1), cells: lines.map((x) => x.cells[i]) })),
    more: width(grid) - fields.length,
  };
}

/**
 * Come sarà l'intervallo dopo aver spostato le celle.
 * @param from per ogni cella di arrivo, quella di partenza (vedi rearrange.ts)
 * @param axis se si spostano righe o colonne intere l'intestazione dice da dove arrivano
 * @param dest posizione del risultato, se va altrove
 */
export function buildRearrangePreview(grid: Grid, from: number[], origin: PreviewOrigin, axis?: LineAxis, dest: PreviewOrigin = origin): PreviewTable {
  const n = width(grid);
  const cols = range(Math.min(n, PREVIEW_COLS));
  const rows = range(Math.min(grid.values.length, PREVIEW_ROWS));
  const rowName = (r: number) => String(origin.row + r + 1);
  const colName = (c: number) => columnLetter(origin.col + c);
  const label = (to: string, source: string) => (to === source ? to : `${to} ← ${source}`);
  return {
    columns: cols.map((c) => ({ label: axis === "columns" ? label(colName(c), colName(from[c] % n)) : columnLetter(dest.col + c) })),
    rows: rows.map((r) => ({
      label: axis === "rows" ? label(rowName(r), rowName(Math.floor(from[r * n] / n))) : String(dest.row + r + 1),
      cells: cols.map((c) => {
        const at = r * n + c;
        const text = shownText(grid, Math.floor(from[at] / n), from[at] % n);
        return cell(text, !axis && text && from[at] !== at ? { state: "moved" } : {});
      }),
    })),
    more: grid.values.length - rows.length,
  };
}

/** Dove finiscono le celle copiate: righe e colonne del foglio di destinazione, con i valori che contengono ora. */
export interface CopyTarget {
  rows: number[];
  cols: number[];
  occupied: (row: number, col: number) => boolean;
}

/** Celle visibili da copiare, nella loro destinazione se è già scelta. */
export function buildCopyPreview(grid: Grid, rows: number[], cols: number[], origin: PreviewOrigin, target?: CopyTarget): { table: PreviewTable; occupied: number } {
  const shownRows = range(Math.min(rows.length, PREVIEW_ROWS));
  const shownCols = range(Math.min(cols.length, PREVIEW_COLS));
  let occupied = 0;
  if (target) for (const r of target.rows) for (const c of target.cols) if (target.occupied(r, c)) occupied++;
  return {
    table: {
      columns: shownCols.map((j) => ({ label: columnLetter(target ? target.cols[j] : origin.col + cols[j]) })),
      rows: shownRows.map((i) => ({
        label: String((target ? target.rows[i] : origin.row + rows[i]) + 1),
        cells: shownCols.map((j) => cell(shownText(grid, rows[i], cols[j]), target?.occupied(target.rows[i], target.cols[j]) ? { state: "overwritten" } : {})),
      })),
      more: rows.length - shownRows.length,
    },
    occupied,
  };
}
