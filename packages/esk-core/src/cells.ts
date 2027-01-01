/**
 * Motore comune degli strumenti che trasformano una cella alla volta (equivalente delle
 * routine "elaboracella" di ESK desktop). Ogni strumento fornisce una CellTransform; qui si
 * decide quali celle elaborare e come scrivere il risultato senza sorprese di Excel.
 */
import type { CellValue, CellWrite, Matrix } from "./types";

/** Contenuto di un intervallo, come lo restituisce Office.js. Tutte le matrici hanno la stessa forma. */
export interface Grid {
  values: Matrix;
  formulas?: Matrix;
  /** Testo visualizzato: serve per le date, il cui valore è un numero seriale. */
  text?: Matrix<string>;
  /** Formati numerici in notazione inglese (`Range.numberFormat`). */
  numberFormats?: Matrix;
  /** true dove la cella contiene un errore (#N/D ecc.). */
  errors?: Matrix<boolean>;
  /** true dove Excel non considera vuota la cella, anche se non si vede nulla. */
  filled?: Matrix<boolean>;
  /** Righe e colonne nascoste o filtrate, da saltare. */
  hidden?: (row: number, col: number) => boolean;
  /** Separatore decimale di Excel (predefinito: virgola). */
  decimalSeparator?: string;
}

export interface Cell {
  value: CellValue;
  /** Il valore come testo, con il separatore decimale locale e le date come si vedono nel foglio. */
  text: string;
  /** Formula completa di "=", solo se la cella contiene una formula. */
  formula?: string;
  isNumber: boolean;
  isDate: boolean;
  /** Numero con un formato percentuale. */
  isPercent: boolean;
  isEmpty: boolean;
}

/** Risultato di una trasformazione. undefined = lasciare la cella com'è. */
export type CellResult =
  | undefined
  /** Testo come se lo digitasse l'utente: "12" diventa il numero 12. */
  | string
  | { number: number; numberFormat?: string }
  /** Testo che deve restare testo anche se sembra un numero. */
  | { text: string; numberFormat?: string }
  | { formula: string; numberFormat?: string };

export type CellTransform = (cell: Cell) => CellResult;

/** I codici di un formato numerico, senza testi tra virgolette, caratteri protetti e spazi di allineamento. */
function formatCodes(format: string): string {
  return format.replace(/"[^"]*"/g, "").replace(/\\./g, "").replace(/_./g, "");
}

export function isPercentFormat(format: CellValue | undefined): boolean {
  return typeof format === "string" && formatCodes(format).includes("%");
}

/** Riconosce i formati di data e ora (in notazione inglese: d, m, y, h, s). */
export function isDateFormat(format: CellValue | undefined): boolean {
  if (typeof format !== "string" || format === "General" || format === "@") return false;
  const codes = formatCodes(format)
    .replace(/\[(?!h|m|s)[^\]]*\]/gi, "")
    .replace(/General/gi, "")
    .split(";")[0];
  return /[dmyhs]/i.test(codes);
}

/** Data seriale di Excel come gg/mm/aaaa, usata solo se la colonna è troppo stretta e mostra ####. */
function serialToText(serial: number): string {
  const d = new Date(Math.round((serial - 25569) * 86400) * 1000);
  const p = (n: number) => String(n).padStart(2, "0");
  const date = `${p(d.getUTCDate())}/${p(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`;
  return serial % 1 === 0 ? date : `${date} ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}:${p(d.getUTCSeconds())}`;
}

/** Equivalente di CStr: numeri con il separatore decimale locale, booleani in italiano. */
export function valueToText(v: CellValue | undefined, decimalSeparator = ","): string {
  if (typeof v === "boolean") return v ? "VERO" : "FALSO";
  if (typeof v === "number") return String(v).replace(".", decimalSeparator);
  return v ?? "";
}

export function readCell(grid: Grid, r: number, c: number): Cell {
  const value = grid.values[r][c] ?? "";
  const f = grid.formulas?.[r]?.[c];
  const isNumber = typeof value === "number";
  const isDate = isNumber && isDateFormat(grid.numberFormats?.[r]?.[c]);
  let text = valueToText(value, grid.decimalSeparator);
  if (isDate) {
    const shown = grid.text?.[r]?.[c] ?? "";
    text = shown && !/^#+$/.test(shown) ? shown : serialToText(value as number);
  }
  return {
    value,
    text,
    // Un testo che inizia con "=" (inserito con l'apostrofo) ha formula uguale al valore
    formula: typeof f === "string" && f.startsWith("=") && f !== value ? f : undefined,
    isNumber,
    isDate,
    isPercent: isNumber && isPercentFormat(grid.numberFormats?.[r]?.[c]),
    isEmpty: value === "",
  };
}

/** Excel conserva 15 cifre: le successive diventano zeri. */
export const MAX_DIGITS = 15;

const PLAIN_NUMBER = /^-?(0|[1-9]\d*)([.,]\d+)?$/;

/**
 * Valore da scrivere in `Range.values` per un testo prodotto da uno strumento.
 * - Un numero scritto nel formato locale diventa un numero vero.
 * - Zeri iniziali, più di 15 cifre o separatori ambigui ("007", "1.234") restano testo,
 *   altrimenti Excel perderebbe cifre o cambierebbe il valore.
 * - Un testo che inizia con = + - @ sarebbe letto come formula: si antepone l'apostrofo.
 */
export function asInput(s: string, decimalSeparator = ","): CellValue {
  const m = PLAIN_NUMBER.exec(s);
  if (m) {
    const sepOk = !m[2] || m[2][0] === decimalSeparator;
    if (sepOk && s.replace(/\D/g, "").length <= MAX_DIGITS) return Number(s.replace(decimalSeparator, "."));
    return `'${s}`;
  }
  if (/^[-+]?[\d.,]*\d[\d.,]*$/.test(s) || /^[=+\-@']/.test(s)) return `'${s}`;
  return s;
}

/** Un codice di sole cifre che Excel rovinerebbe leggendolo come numero: zeri iniziali o più di 15 cifre. */
export function isFragileCode(s: string): boolean {
  return /^[-+]?\d+$/.test(s) && (/^[-+]?0\d/.test(s) || s.replace(/\D/g, "").length > MAX_DIGITS);
}

/** Testo che deve restare testo: con l'apostrofo, che Excel non mostra. */
export function asText(s: string): CellValue {
  return s === "" ? "" : `'${s}`;
}

/**
 * Valore di una cella da riscrivere identico in un'altra. L'apostrofo si aggiunge solo ai testi che
 * Excel trasformerebbe in numero, data, valore logico o formula ("007", "1/2", "mar 24", "VERO").
 */
export function literal(v: CellValue): CellValue {
  if (typeof v !== "string" || v === "") return v;
  const converts = /^[^\p{L}]/u.test(v) || /^\p{L}{3,10}[\s.\-/]*[\d\s\-/.,:]+$/u.test(v) || /^(true|false|vero|falso)$/i.test(v.trim());
  return converts ? `'${v}` : v;
}

/** La cella appare vuota: niente, solo spazi (anche unificatori) o caratteri non stampabili (IsReallyEmpty di VBA). */
export function looksEmpty(v: CellValue): boolean {
  return typeof v === "string" && /^[\x00-\x20\xa0]*$/.test(v);
}

export interface CellChange extends CellWrite {
  before: string;
  after: string;
}

/**
 * Applica una trasformazione a tutte le celle visibili; restituisce solo quelle che cambiano.
 * @param includeErrors elabora anche le celle con errori, che di norma si saltano
 */
export function planCells(grid: Grid, transform: CellTransform, includeErrors = false): CellChange[] {
  const out: CellChange[] = [];
  const dec = grid.decimalSeparator ?? ",";
  for (let row = 0; row < grid.values.length; row++) {
    for (let col = 0; col < grid.values[row].length; col++) {
      if ((!includeErrors && grid.errors?.[row]?.[col]) || grid.hidden?.(row, col)) continue;
      const cell = readCell(grid, row, col);
      const res = transform(cell);
      if (res === undefined) continue;
      const before = cell.text;
      if (typeof res === "string") {
        if (res !== before) out.push({ row, col, value: asInput(res, dec), before, after: res });
        continue;
      }
      const currentFormat = grid.numberFormats?.[row]?.[col];
      const numberFormat = res.numberFormat !== undefined && res.numberFormat !== currentFormat ? res.numberFormat : undefined;
      const fmt = numberFormat === undefined ? {} : { numberFormat };
      if ("formula" in res) {
        out.push({ row, col, formula: res.formula, ...fmt, before: cell.formula ?? before, after: res.formula });
      } else if ("number" in res) {
        const after = valueToText(res.number, dec);
        if (res.number !== cell.value) out.push({ row, col, value: res.number, ...fmt, before, after });
        else if (numberFormat !== undefined) out.push({ row, col, ...fmt, before, after });
      } else if (res.text !== cell.value || cell.formula) {
        out.push({ row, col, value: asText(res.text), ...fmt, before, after: res.text });
      }
    }
  }
  return out;
}

/** Il testo sembra un numero (IsNumeric di VBA): gli strumenti sul testo lo saltano. */
export function looksNumeric(s: string): boolean {
  const x = s.trim();
  return x !== "" && /^[-+]?(\d+([.,]\d*)*|[.,]\d+)(e[-+]?\d+)?$/i.test(x);
}

/** Racchiude il testo tra virgolette per usarlo in una formula. */
export function formulaString(s: string): string {
  return `"${s.replaceAll('"', '""')}"`;
}
