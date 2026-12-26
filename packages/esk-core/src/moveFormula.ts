/**
 * Riscrive una formula quando la sua cella finisce in un altro foglio o file insieme solo ad alcune
 * righe e colonne dell'intervallo di partenza (Dividi foglio).
 *
 * Il risultato è quello che si avrebbe eliminando dal foglio le righe escluse: un riferimento segue la
 * cella a cui punta e un intervallo si restringe alle righe rimaste. Quello che resta fuori si legge
 * dal foglio di partenza, se il risultato sta nella stessa cartella; in un file la formula non si può
 * trasferire (null) e la cella mantiene il valore.
 */
import { columnIndex, columnLetter } from "./address";
import { CLASSIC_FUNCTIONS, FUTURE_FUNCTIONS, POSITIONAL_FUNCTIONS, RANGE_FUNCTIONS } from "./formulaFunctions";
import type { Rect } from "./region";
import { quoteSheetName, splitAddress } from "./sheetNames";
import type { SplitAxis } from "./splitSheet";

/** Tabella del foglio di partenza, per tradurre i riferimenti strutturati. Posizioni nel foglio, da 0. */
export interface SourceTable {
  name: string;
  /** Righe di dati, senza intestazione e totale. */
  data: Rect;
  headerRow?: number;
  totalRow?: number;
  columns: string[];
}

export interface MoveContext {
  sheet: string;
  /** Righe e colonne tenute, come posizioni nel foglio di partenza, in ordine crescente. */
  rows: number[];
  cols: number[];
  /** Prima cella del risultato nel foglio nuovo. */
  origin: { row: number; col: number };
  /** Verso della divisione: solo in questo verso un intervallo si può restringere. */
  axis: SplitAxis;
  /** "sheet" = nuovo foglio della stessa cartella; "file" = altro file. */
  output: "sheet" | "file";
  tables: SourceTable[];
}

export interface MoveOptions {
  /**
   * La formula vale per più celle (formattazione condizionale): i riferimenti relativi devono restare
   * validi per tutte, non solo per la prima.
   */
  shared?: boolean;
  /** Cella per cui è scritta la formula, se diversa da quella di arrivo: i riferimenti relativi si spostano. */
  writtenFor?: { row: number; col: number };
}

type Token =
  | { type: "text" | "number" | "op" | "error" | "space"; raw: string }
  | { type: "function"; raw: string; name: string }
  | { type: "name"; raw: string }
  | { type: "structured"; raw: string; table: string; spec: string }
  | { type: "ref"; raw: string; sheet?: string; address: string };

const NAME = /^[\p{L}_\\][\p{L}\p{N}_.\\?]*/u;
const SHEET = /^(?:'(?:[^']|'')+'|[\p{L}\p{N}_.[\]]+)!/u;
const REF = /^(?:\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d{1,7}:\$?\d{1,7})(?![\p{L}\p{N}_.(![])/iu;
const ERROR = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)/;

function closingBracket(s: string, start: number): number {
  let depth = 0;
  for (let i = start; i < s.length; i++) {
    if (s[i] === "'") i++;
    else if (s[i] === "[") depth++;
    else if (s[i] === "]" && --depth === 0) return i;
  }
  return -1;
}

/** Scompone la formula, senza "=" iniziale; null se c'è qualcosa che non si riconosce. */
function tokenize(formula: string): Token[] | null {
  const out: Token[] = [];
  let s = formula;
  const push = (t: Token) => {
    out.push(t);
    s = s.slice(t.raw.length);
  };
  while (s) {
    let m: RegExpExecArray | null;
    if ((m = /^\s+/.exec(s))) push({ type: "space", raw: m[0] });
    else if ((m = /^"(?:[^"]|"")*"/.exec(s))) push({ type: "text", raw: m[0] });
    else if ((m = ERROR.exec(s))) push({ type: "error", raw: m[0] });
    else if ((m = SHEET.exec(s))) {
      const r = REF.exec(s.slice(m[0].length));
      if (!r) return null;
      push({ type: "ref", raw: m[0] + r[0], sheet: splitAddress(m[0]).sheet, address: r[0] });
    } else if ((m = REF.exec(s)) && validRef(m[0])) push({ type: "ref", raw: m[0], address: m[0] });
    else if (s[0] === "[") {
      const end = closingBracket(s, 0);
      if (end < 0) return null;
      push({ type: "structured", raw: s.slice(0, end + 1), table: "", spec: s.slice(1, end) });
    } else if ((m = /^(?:\d+\.?\d*|\.\d+)(?:E[-+]?\d+)?/i.exec(s))) push({ type: "number", raw: m[0] });
    else if ((m = NAME.exec(s))) {
      const next = s[m[0].length];
      if (next === "(") push({ type: "function", raw: m[0], name: m[0].toUpperCase() });
      else if (next === "[") {
        const end = closingBracket(s, m[0].length);
        if (end < 0) return null;
        push({ type: "structured", raw: s.slice(0, end + 1), table: m[0], spec: s.slice(m[0].length + 1, end) });
      } else push({ type: "name", raw: m[0] });
    } else if ((m = /^(?:<=|>=|<>|[-+*/^&=<>%(),{};:@#])/.exec(s))) push({ type: "op", raw: m[0] });
    else return null;
  }
  return out;
}

interface Edge {
  row?: number;
  col?: number;
  absRow: boolean;
  absCol: boolean;
}

function parseEdge(s: string): Edge {
  const m = /^(\$?)([A-Z]*)(\$?)(\d*)$/i.exec(s)!;
  // In "$5" il dollaro riguarda la riga
  const rowOnly = m[2] === "";
  return {
    col: rowOnly ? undefined : columnIndex(m[2]),
    row: m[4] === "" ? undefined : Number(m[4]) - 1,
    absCol: !rowOnly && m[1] === "$",
    absRow: rowOnly ? m[1] === "$" : m[3] === "$",
  };
}

function validRef(ref: string): boolean {
  return ref.split(":").every((p) => {
    const e = parseEdge(p);
    return (e.col === undefined || e.col < 16384) && (e.row === undefined || (e.row >= 0 && e.row < 1048576));
  });
}

function edgeText(e: Edge): string {
  return (e.col === undefined ? "" : (e.absCol ? "$" : "") + columnLetter(e.col)) + (e.row === undefined ? "" : (e.absRow ? "$" : "") + (e.row + 1));
}

/** Posizione del primo elemento >= x in un elenco ordinato. */
function lowerBound(a: number[], x: number): number {
  let lo = 0;
  let hi = a.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (a[mid] < x) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

const isContiguous = (a: number[]) => a.length === 0 || a[a.length - 1] - a[0] === a.length - 1;

/** Estremi di arrivo di un tratto [from, to]; null se non resta niente o se si perde una linea che non si può perdere. */
function mapSpan(kept: number[], origin: number, from: number, to: number, canShrink: boolean): [number, number] | null {
  const a = lowerBound(kept, from);
  const b = lowerBound(kept, to + 1) - 1;
  if (b < a) return null;
  if (!canShrink && b - a !== to - from) return null;
  return [origin + a, origin + b];
}

const SPECIAL = /^#(this row|data|all|headers|totals)$/i;

/** Riferimento strutturato (Tabella1[Importo], [@Importo]) → riferimento A1. */
function resolveStructured(spec: string, table: SourceTable, row: number): string | null {
  let body = spec.trim();
  let thisRow = false;
  if (body.startsWith("@")) {
    thisRow = true;
    body = body.slice(1).trim();
  }
  const items: string[] = [];
  let isRange = false;
  if (body.startsWith("[")) {
    for (let i = 0; i < body.length; ) {
      if (body[i] === "[") {
        const end = closingBracket(body, i);
        if (end < 0) return null;
        items.push(body.slice(i + 1, end));
        i = end + 1;
      } else {
        if (body[i] === ":") isRange = true;
        else if (!/[,\s]/.test(body[i])) return null;
        i++;
      }
    }
  } else if (body) items.push(body);

  const { data } = table;
  let top = data.row;
  let bottom = data.row + data.rows - 1;
  const names: string[] = [];
  let special = 0;
  for (const it of items) {
    const m = SPECIAL.exec(it.trim());
    if (!m) {
      names.push(it.replace(/'(.)/g, "$1"));
      continue;
    }
    special++;
    const kind = m[1].toLowerCase();
    if (kind === "this row") thisRow = true;
    else if (kind === "all") {
      top = table.headerRow ?? top;
      bottom = table.totalRow ?? bottom;
    } else if (kind === "headers" || kind === "totals") {
      const at = kind === "headers" ? table.headerRow : table.totalRow;
      if (at === undefined) return null;
      top = bottom = at;
    }
  }
  if (special > 1 || (isRange ? names.length !== 2 : names.length > 1)) return null;
  if (thisRow) {
    if (row < top || row > bottom) return null;
    top = bottom = row;
  }
  const at = names.map((n) => table.columns.findIndex((c) => c.toLowerCase() === n.toLowerCase()));
  if (at.includes(-1)) return null;
  const left = data.col + (at.length ? Math.min(...at) : 0);
  const right = data.col + (at.length ? Math.max(...at) : table.columns.length - 1);
  const abs = !thisRow;
  const a = edgeText({ row: top, col: left, absRow: abs, absCol: abs });
  const b = edgeText({ row: bottom, col: right, absRow: abs, absCol: abs });
  return a === b ? a : `${a}:${b}`;
}

/** Sposta un riferimento al foglio di partenza; null se la formula non si può trasferire. */
function moveRef(address: string, ctx: MoveContext, cell: { row: number; col: number }, o: MoveOptions): string | null {
  const parts = address.split(":").map(parseEdge);
  if (o.writtenFor) {
    for (const e of parts) {
      if (e.row !== undefined && !e.absRow) e.row += cell.row - o.writtenFor.row;
      if (e.col !== undefined && !e.absCol) e.col += cell.col - o.writtenFor.col;
      if ((e.row ?? 0) < 0 || (e.col ?? 0) < 0) return null;
    }
  }
  if (o.shared) {
    // Un riferimento relativo a un'altra riga (o colonna) è giusto per tutte le celle solo se non mancano righe in mezzo
    const rowsOk = isContiguous(ctx.rows);
    const colsOk = isContiguous(ctx.cols);
    for (const e of parts) {
      if (e.row !== undefined && !e.absRow && e.row !== cell.row && !rowsOk) return null;
      if (e.col !== undefined && !e.absCol && e.col !== cell.col && !colsOk) return null;
    }
  }
  const [a, b = a] = parts;
  const single = parts.length === 1;
  const moved = [{ ...a }, { ...b }];
  let inside = true;
  if (a.row !== undefined && b.row !== undefined) {
    const swap = a.row > b.row;
    const span = mapSpan(ctx.rows, ctx.origin.row, swap ? b.row : a.row, swap ? a.row : b.row, !single && ctx.axis === "rows");
    if (span) [moved[0].row, moved[1].row] = swap ? [span[1], span[0]] : span;
    else inside = false;
  }
  if (a.col !== undefined && b.col !== undefined) {
    const swap = a.col > b.col;
    const span = mapSpan(ctx.cols, ctx.origin.col, swap ? b.col : a.col, swap ? a.col : b.col, !single && ctx.axis === "columns");
    if (span) [moved[0].col, moved[1].col] = swap ? [span[1], span[0]] : span;
    else inside = false;
  }
  if (inside) return single ? edgeText(moved[0]) : `${edgeText(moved[0])}:${edgeText(moved[1])}`;
  if (ctx.output === "file" || o.shared) return null;
  return `${quoteSheetName(ctx.sheet)}!${parts.map(edgeText).join(":")}`;
}

function rangeShape(address: string): { multi: boolean; block: boolean } {
  const [a, b] = address.split(":").map(parseEdge);
  if (!b) return { multi: false, block: false };
  const rows = a.row === undefined || a.row !== b.row;
  const cols = a.col === undefined || a.col !== b.col;
  return { multi: rows || cols, block: rows && cols };
}

/**
 * In un file una formula che lavora su matrici ("=SOMMA(A1:A9*B1:B9)") va marcata in modo speciale:
 * qui si accetta solo un intervallo che è un argomento intero di una funzione che ne vuole uno.
 */
function rangesAreArguments(tokens: Token[]): boolean {
  const t = tokens.filter((x) => x.type !== "space");
  const stack: string[] = [];
  for (let i = 0; i < t.length; i++) {
    const x = t[i];
    if (x.type === "op" && x.raw === "(") stack.push(t[i - 1]?.type === "function" ? (t[i - 1] as { name: string }).name : (stack[stack.length - 1] ?? ""));
    else if (x.type === "op" && x.raw === ")") stack.pop();
    else if (x.type === "ref") {
      const shape = rangeShape(x.address);
      if (!shape.multi) continue;
      const fn = stack[stack.length - 1];
      if (fn === "SUMPRODUCT") continue;
      // Con una zona di più righe e colonne CERCA.X può restituire più celle
      if (!RANGE_FUNCTIONS.has(fn ?? "") || (fn === "XLOOKUP" && shape.block)) return false;
      const isEdge = (y: Token | undefined, chars: string) => y?.type === "op" && chars.includes(y.raw);
      if (!isEdge(t[i - 1], "(,") || !isEdge(t[i + 1], "),")) return false;
    }
  }
  return true;
}

/**
 * Formula (con "=") riscritta per la nuova posizione, o null se non si può trasferire.
 * @param cell posizione della cella nel foglio di partenza
 */
export function moveFormula(formula: string, cell: { row: number; col: number }, ctx: MoveContext, o: MoveOptions = {}): string | null {
  const tokens = tokenize(formula.replace(/^=/, ""));
  if (!tokens) return null;
  const toFile = ctx.output === "file";
  const out: Token[] = [];
  for (let i = 0; i < tokens.length; i++) {
    let x = tokens[i];
    if (x.type === "name") {
      const table = ctx.tables.find((y) => y.name.toLowerCase() === x.raw.toLowerCase());
      if (table) x = { type: "structured", raw: x.raw, table: x.raw, spec: "" };
      else if (!/^(true|false)$/i.test(x.raw) && toFile) return null;
    }
    if (x.type === "structured") {
      const { table: name, spec } = x;
      const inside = (y: SourceTable) =>
        cell.row >= y.data.row && cell.row < y.data.row + y.data.rows && cell.col >= y.data.col && cell.col < y.data.col + y.data.cols;
      const table = ctx.tables.find((y) => (name ? y.name.toLowerCase() === name.toLowerCase() : inside(y)));
      if (!table) {
        // Tabella di un altro foglio: nella stessa cartella il riferimento resta valido
        if (toFile || !name) return null;
        out.push(x);
        continue;
      }
      const address = resolveStructured(spec, table, cell.row);
      if (!address) return null;
      x = { type: "ref", raw: address, address };
    }
    if (x.type === "ref") {
      const local = x.sheet === undefined || x.sheet.toLowerCase() === ctx.sheet.toLowerCase();
      if (!local) {
        if (toFile) return null;
        out.push(x);
        continue;
      }
      const address = moveRef(x.address, ctx, cell, o);
      if (!address) return null;
      out.push({ type: "ref", raw: address, address: splitAddress(address).address });
      continue;
    }
    if (x.type === "function") {
      if (POSITIONAL_FUNCTIONS.has(x.name)) return null;
      if (toFile && !CLASSIC_FUNCTIONS.has(x.name)) {
        if (!FUTURE_FUNCTIONS.has(x.name)) return null;
        x = { ...x, raw: `_xlfn.${x.name}` };
      }
    }
    if (x.type === "op") {
      // Riferimenti costruiti (A1:INDICE(…)), versati (A1#) e intersezioni implicite
      if (x.raw === ":" || x.raw === "#") return null;
      if (toFile && /[{}@;]/.test(x.raw)) return null;
    }
    // Lo spazio tra due riferimenti è l'operatore di intersezione
    if (x.type === "space" && tokens[i - 1]?.type === "ref" && tokens[i + 1]?.type === "ref") return null;
    out.push(x);
  }
  if (toFile && !o.shared && !rangesAreArguments(out)) return null;
  return `=${out.map((x) => x.raw).join("")}`;
}

export interface RelocateContext {
  sheet: string;
  tables: SourceTable[];
  /** Dove finisce una zona del foglio; null se nessun riferimento può più indicarla. */
  move: (r: Rect) => Rect | null;
}

const SHEET_SIZE = { rows: 1048576, cols: 16384 };

function addressRect(address: string): Rect {
  const [a, b = a] = address.split(":").map(parseEdge);
  const span = (x: number | undefined, y: number | undefined, size: number) => (x === undefined || y === undefined ? [0, size] : [Math.min(x, y), Math.abs(x - y) + 1]);
  const [row, rows] = span(a.row, b.row, SHEET_SIZE.rows);
  const [col, cols] = span(a.col, b.col, SHEET_SIZE.cols);
  return { row, col, rows, cols };
}

const sameRect = (a: Rect, b: Rect) => a.row === b.row && a.col === b.col && a.rows === b.rows && a.cols === b.cols;

/**
 * Riscrive una formula quando le celle dello stesso foglio si scambiano di posto (Specchia, Ordina in modo
 * casuale…): ogni riferimento segue le celle a cui puntava, come con Taglia e Incolla. null se non è possibile.
 */
export function relocateFormula(formula: string, from: { row: number; col: number }, to: { row: number; col: number }, ctx: RelocateContext): string | null {
  const tokens = tokenize(formula.replace(/^=/, ""));
  if (!tokens) return null;
  const out: string[] = [];
  for (const x of tokens) {
    if (x.type === "function" && POSITIONAL_FUNCTIONS.has(x.name)) return null;
    // Riferimenti costruiti (A1:INDICE(…)) e versati (A1#)
    if (x.type === "op" && (x.raw === ":" || x.raw === "#")) return null;
    if (x.type === "ref" && (x.sheet === undefined || x.sheet.toLowerCase() === ctx.sheet.toLowerCase())) {
      const rect = addressRect(x.address);
      const moved = ctx.move(rect);
      if (!moved) return null;
      if (sameRect(rect, moved)) out.push(x.raw);
      else {
        const edges = x.address.split(":").map(parseEdge);
        const last = edges[1] ?? edges[0];
        const a = edgeText({ ...edges[0], row: moved.row, col: moved.col });
        const b = edgeText({ ...last, row: moved.row + moved.rows - 1, col: moved.col + moved.cols - 1 });
        out.push(x.raw.slice(0, x.raw.length - x.address.length) + (edges.length > 1 ? `${a}:${b}` : a));
      }
      continue;
    }
    if (x.type === "structured") {
      const inside = (t: SourceTable) => from.row >= t.data.row && from.row < t.data.row + t.data.rows && from.col >= t.data.col && from.col < t.data.col + t.data.cols;
      const table = ctx.tables.find((t) => (x.table ? t.name.toLowerCase() === x.table.toLowerCase() : inside(t)));
      if (!table && !x.table) return null;
      if (table) {
        const before = resolveStructured(x.spec, table, from.row);
        const moved = before && ctx.move(addressRect(before));
        if (!moved) return null;
        // [@Importo] resta com'è se dalla nuova riga indica proprio la cella spostata
        const after = resolveStructured(x.spec, table, to.row);
        if (!after || !sameRect(addressRect(after), moved)) {
          const edge = (row: number, col: number) => edgeText({ row, col, absRow: false, absCol: false });
          const a = edge(moved.row, moved.col);
          const b = edge(moved.row + moved.rows - 1, moved.col + moved.cols - 1);
          out.push(a === b ? a : `${a}:${b}`);
          continue;
        }
      }
    }
    out.push(x.raw);
  }
  return `=${out.join("")}`;
}

/** Zone di arrivo di alcune zone di partenza: ognuna si restringe alle righe e colonne tenute. */
export function moveRects(rects: Rect[], ctx: Pick<MoveContext, "rows" | "cols" | "origin">): Rect[] {
  const out: Rect[] = [];
  for (const r of rects) {
    const rows = mapSpan(ctx.rows, ctx.origin.row, r.row, r.row + r.rows - 1, true);
    const cols = mapSpan(ctx.cols, ctx.origin.col, r.col, r.col + r.cols - 1, true);
    if (rows && cols) out.push({ row: rows[0], col: cols[0], rows: rows[1] - rows[0] + 1, cols: cols[1] - cols[0] + 1 });
  }
  return out;
}
