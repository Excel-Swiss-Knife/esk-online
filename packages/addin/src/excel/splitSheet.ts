/** Dividi foglio: legge l'intervallo, crea le parti e le scrive in nuovi fogli o in file. */
import {
  buildCsv,
  buildXlsx,
  buildZip,
  cleanFileName,
  columnLetter,
  groupByValue,
  pairRuns,
  piecesByStep,
  piecesByValue,
  planSheetNames,
  readCell,
  uniqueNames,
  cleanSheetName,
  type Cell,
  type CellStyle,
  type Grid,
  type SplitAxis,
  type SplitPiece,
  type ValueGroup,
  type XlsxCell,
} from "@esk/core";
import { t } from "../i18n";
import { checkStructure, ToolError } from "./errors";
import { cellStyles } from "./formats";
import { loadGrid, visibleLines, type Lines } from "./grid";
import { getRange, type TargetRange } from "./range";

export interface SplitSheetOptions {
  axis: SplitAxis;
  headers: number;
  by: "value" | "step";
  /** Colonna (o riga) con i valori, relativa all'intervallo. */
  key: number;
  step: number;
  /** Chiavi dei gruppi da creare; se manca si creano tutti. */
  selected?: string[];
  dropKey: boolean;
  keepFormats: boolean;
  samePosition: boolean;
}

export interface SheetsOptions extends SplitSheetOptions {
  valuesOnly: boolean;
  pageSetup: boolean;
  /** Elimina i fogli che hanno già il nome di una parte, invece di numerare quello nuovo. */
  overwrite: boolean;
}

export type FileFormat = "xlsx" | "csv";

export interface FilesOptions extends SplitSheetOptions {
  format: FileFormat;
  separator: string;
  prefix: string;
}

export interface OutputFile {
  name: string;
  data: Uint8Array<ArrayBuffer>;
}

/** Oltre questo numero di fogli Excel diventa ingestibile: meglio i file. */
export const MAX_SHEETS = 200;
/** Copie di blocchi per richiesta a Excel. */
const COPIES_PER_SYNC = 300;

export type Progress = (text: string) => void;

async function keyCells(ctx: Excel.RequestContext, target: TargetRange, axis: SplitAxis, key: number): Promise<Cell[]> {
  const line = axis === "rows" ? { ...target, col: target.col + key, cols: 1 } : { ...target, row: target.row + key, rows: 1 };
  const grid = await loadGrid(ctx, line, false);
  return Array.from({ length: axis === "rows" ? target.rows : target.cols }, (_, i) => (axis === "rows" ? readCell(grid, i, 0) : readCell(grid, 0, i)));
}

async function readGroups(ctx: Excel.RequestContext, target: TargetRange, o: Pick<SplitSheetOptions, "axis" | "headers" | "key">, lines: Lines): Promise<ValueGroup[]> {
  return groupByValue(await keyCells(ctx, target, o.axis, o.key), o.axis === "rows" ? lines.rows : lines.cols, o.headers);
}

/** Valori distinti della colonna (o riga) scelta, per l'elenco nella maschera. */
export async function listGroups(target: TargetRange, o: Pick<SplitSheetOptions, "axis" | "headers" | "key">): Promise<ValueGroup[]> {
  return Excel.run(async (ctx) => readGroups(ctx, target, o, await visibleLines(ctx, target)));
}

/** Voci dell'elenco "colonna (o riga) con i valori": intestazione e lettera, oppure numero di riga. */
export async function listLines(target: TargetRange, axis: SplitAxis, headers: number): Promise<string[]> {
  return Excel.run(async (ctx) => {
    const byRows = axis === "rows";
    const names = Array.from({ length: byRows ? target.cols : target.rows }, (_, i) =>
      byRows ? t("splitSheet.column", { name: columnLetter(target.col + i) }) : t("splitSheet.row", { name: target.row + i + 1 }),
    );
    const at = Math.min(headers, byRows ? target.rows : target.cols) - 1;
    if (at < 0) return names;
    const line = getRange(ctx, byRows ? { ...target, row: target.row + at, rows: 1 } : { ...target, col: target.col + at, cols: 1 });
    line.load("text");
    await ctx.sync();
    const text = byRows ? line.text[0] : line.text.map((r) => r[0]);
    return names.map((n, i) => (text[i] ? `${text[i]} (${n})` : n));
  });
}

async function planPieces(ctx: Excel.RequestContext, target: TargetRange, o: SplitSheetOptions): Promise<SplitPiece[]> {
  const lines = await visibleLines(ctx, target);
  const context = { axis: o.axis, headers: o.headers, visibleRows: lines.rows, visibleCols: lines.cols };
  let pieces: SplitPiece[];
  if (o.by === "step") pieces = piecesByStep(context, o.step);
  else {
    const groups = await readGroups(ctx, target, o, lines);
    pieces = piecesByValue(context, o.selected ? groups.filter((g) => o.selected!.includes(g.key)) : groups, o.key, o.dropKey);
  }
  if (!pieces.length) throw new ToolError("splitSheet.noPieces");
  return pieces;
}

/** Nome di partenza di ogni parte: il valore, oppure il nome del foglio con un numero. */
function labels(pieces: SplitPiece[], sheet: string): string[] {
  return pieces.map((p, i) => (p.label === undefined ? `${sheet.slice(0, 26)}_${String(i + 1).padStart(3, "0")}` : p.label.trim() || t("splitSheet.emptyName")));
}

const PAGE_PROPS =
  "blackAndWhite,bottomMargin,centerHorizontally,centerVertically,draftMode,firstPageNumber,footerMargin,headerMargin,leftMargin,orientation,paperSize,printComments,printErrors,printGridlines,printHeadings,printOrder,rightMargin,topMargin,zoom";
const HEADER_PROPS = "leftHeader,centerHeader,rightHeader,leftFooter,centerFooter,rightFooter";

/** Impostazioni di pagina del foglio, da applicare ai nuovi. Le proprietà nulle si saltano. */
async function readPageSetup(ctx: Excel.RequestContext, sheet: Excel.Worksheet) {
  const page = sheet.pageLayout;
  page.load(PAGE_PROPS);
  page.headersFooters.defaultForAllPages.load(HEADER_PROPS);
  await ctx.sync();
  const defined = (o: object, keys: string) =>
    Object.fromEntries(keys.split(",").map((k) => [k, (o as Record<string, unknown>)[k]]).filter(([, v]) => v !== null && v !== undefined && v !== ""));
  const layout = defined(page, PAGE_PROPS);
  if (layout.zoom) layout.zoom = Object.fromEntries(Object.entries(layout.zoom as object).filter(([, v]) => v !== null && v !== undefined));
  const headers = defined(page.headersFooters.defaultForAllPages, HEADER_PROPS);
  return (dest: Excel.Worksheet) => {
    dest.pageLayout.set(layout);
    dest.pageLayout.headersFooters.defaultForAllPages.set(headers);
  };
}

/** Larghezze delle colonne e altezze delle righe dell'intervallo, in punti. */
async function readSizes(ctx: Excel.RequestContext, target: TargetRange) {
  const rng = getRange(ctx, target);
  const cols = rng.getColumnProperties({ format: { columnWidth: true } });
  const rows = rng.getRowProperties({ format: { rowHeight: true } });
  await ctx.sync();
  return {
    colWidths: cols.value.map((c) => c.format?.columnWidth),
    rowHeights: rows.value.map((r) => r.format?.rowHeight),
  };
}

/** Crea un foglio per ogni parte, in fondo alla cartella. Restituisce gli id dei fogli creati. */
export async function splitToSheets(target: TargetRange, o: SheetsOptions, progress: Progress): Promise<string[]> {
  const created: string[] = [];
  try {
    await Excel.run(async (ctx) => {
      await checkStructure(ctx);
      const pieces = await planPieces(ctx, target, o);
      if (pieces.length > MAX_SHEETS) throw new ToolError("splitSheet.tooManySheets", { count: pieces.length, max: MAX_SHEETS });

      const sheets = ctx.workbook.worksheets;
      sheets.load("items/name");
      const src = sheets.getItem(target.sheet);
      const sizes = await readSizes(ctx, target);
      const grid = o.keepFormats ? undefined : await loadGrid(ctx, target, false);
      const applyPageSetup = o.pageSetup ? await readPageSetup(ctx, src) : undefined;

      const existing = sheets.items;
      const wanted = labels(pieces, target.sheet);
      const names = planSheetNames(wanted, existing.map((s) => s.name));

      const origin = o.samePosition ? { row: target.row, col: target.col } : { row: 0, col: 0 };
      let pending = 0;
      for (const [i, piece] of pieces.entries()) {
        progress(t("splitSheet.progress", { n: i + 1, total: pieces.length }));
        const ws = sheets.add(names[i]);
        ws.load("id");
        await ctx.sync();
        created.push(ws.id);
        const colRuns = pairRuns(piece.cols);
        for (const c of piece.cols.keys()) {
          const w = sizes.colWidths[piece.cols[c]];
          if (w) ws.getRangeByIndexes(0, origin.col + c, 1, 1).format.columnWidth = w;
        }
        for (const r of pairRuns(piece.rows)) {
          for (const c of colRuns) {
            const from = src.getRangeByIndexes(target.row + r.src, target.col + c.src, r.count, c.count);
            const to = ws.getRangeByIndexes(origin.row + r.dst, origin.col + c.dst, r.count, c.count);
            if (o.keepFormats) {
              if (o.valuesOnly) {
                to.copyFrom(from, Excel.RangeCopyType.formats);
                to.copyFrom(from, Excel.RangeCopyType.values);
              } else to.copyFrom(from, Excel.RangeCopyType.all);
            } else {
              // Senza formati si tiene quello numerico, altrimenti le date diventerebbero numeri
              to.numberFormat = grid!.numberFormats!.slice(r.src, r.src + r.count).map((row) => row.slice(c.src, c.src + c.count));
              to.copyFrom(from, o.valuesOnly ? Excel.RangeCopyType.values : Excel.RangeCopyType.formulas);
            }
            if (++pending >= COPIES_PER_SYNC) {
              await ctx.sync();
              pending = 0;
            }
          }
        }
        if (o.keepFormats) {
          // Righe vicine con la stessa altezza si impostano insieme
          let start = 0;
          const heightAt = (k: number) => sizes.rowHeights[piece.rows[k]];
          for (let k = 1; k <= piece.rows.length; k++) {
            if (k < piece.rows.length && heightAt(k) === heightAt(start)) continue;
            const h = heightAt(start);
            if (h) ws.getRangeByIndexes(origin.row + start, 0, k - start, 1).format.rowHeight = h;
            start = k;
          }
        }
        applyPageSetup?.(ws);
        await ctx.sync();
        pending = 0;
      }

      if (o.overwrite) {
        // I vecchi fogli si eliminano solo ora che i nuovi sono completi. Quello di partenza non si
        // elimina mai, anche se ha il nome di una parte.
        const final = planSheetNames(wanted, [target.sheet]);
        const replaced = new Set(final.map((n) => n.toLowerCase()));
        for (const s of existing) if (s.name !== target.sheet && replaced.has(s.name.toLowerCase())) s.delete();
        await ctx.sync();
        final.forEach((name, i) => {
          if (name !== names[i]) sheets.getItem(created[i]).name = name;
        });
        await ctx.sync();
      }
    });
  } catch (e) {
    // Non si lasciano fogli a metà
    if (created.length) await deleteSheets(created).catch(() => undefined);
    throw e;
  }
  return created;
}

/** Elimina i fogli creati dall'ultima divisione. */
export async function deleteSheets(ids: string[]): Promise<void> {
  await Excel.run(async (ctx) => {
    const found = ids.map((id) => ctx.workbook.worksheets.getItemOrNullObject(id));
    found.forEach((s) => s.load("isNullObject"));
    await ctx.sync();
    for (const s of found) if (!s.isNullObject) s.delete();
    await ctx.sync();
  });
}

/** Costruisce un file per ogni parte. Non modifica la cartella di lavoro. */
export async function splitToFiles(target: TargetRange, o: FilesOptions, progress: Progress): Promise<OutputFile[]> {
  return Excel.run(async (ctx) => {
    const pieces = await planPieces(ctx, target, o);
    progress(t("splitSheet.reading"));
    const grid: Grid = await loadGrid(ctx, target, false);
    const base = labels(pieces, target.sheet);
    const names = uniqueNames(base.map((n) => cleanFileName(o.prefix + n)));

    if (o.format === "csv") {
      return pieces.map((p, i) => ({
        name: `${names[i]}.csv`,
        data: buildCsv(p.rows.map((r) => p.cols.map((c) => shownText(grid, r, c))), o.separator),
      }));
    }

    const sizes = await readSizes(ctx, target);
    const formatOnly = new Map<string, CellStyle>();
    const styles = o.keepFormats
      ? await cellStyles(ctx, target, grid, (n) => progress(t("splitSheet.readingFormats", { percent: n })))
      : grid.numberFormats!.map((row) =>
          row.map((f) => {
            const numberFormat = String(f);
            if (!formatOnly.has(numberFormat)) formatOnly.set(numberFormat, { numberFormat });
            return formatOnly.get(numberFormat)!;
          }),
        );
    const files: OutputFile[] = [];
    for (const [i, p] of pieces.entries()) {
      const rows = p.rows.map((r) => p.cols.map((c): XlsxCell => ({ value: grid.values[r][c], isError: grid.errors?.[r][c], style: styles[r][c] })));
      files.push({
        name: `${names[i]}.xlsx`,
        data: buildXlsx({
          name: cleanSheetName(base[i]),
          rows,
          colWidths: p.cols.map((c) => sizes.colWidths[c]),
          rowHeights: o.keepFormats ? p.rows.map((r) => sizes.rowHeights[r]) : undefined,
          origin: o.samePosition ? { row: target.row, col: target.col } : undefined,
        }),
      });
    }
    return files;
  });
}

/** Testo come si vede nella cella; se la colonna è troppo stretta (####) si usa il valore. */
function shownText(grid: Grid, r: number, c: number): string {
  const shown = grid.text![r][c];
  return /^#+$/.test(shown) ? readCell(grid, r, c).text : shown;
}

export function zipFiles(files: OutputFile[], name: string): OutputFile {
  return { name: `${cleanFileName(name)}.zip`, data: buildZip(files) };
}

/** Apre un file .xlsx come nuova cartella di lavoro, che l'utente può salvare dove vuole. */
export async function openAsWorkbook(file: OutputFile): Promise<void> {
  let binary = "";
  for (let i = 0; i < file.data.length; i += 0x8000) binary += String.fromCharCode(...file.data.subarray(i, i + 0x8000));
  await Excel.createWorkbook(btoa(binary));
}
