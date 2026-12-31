/**
 * Strumenti sui numeri — porting di frmConvertTextToNumbers, frmAddLeadingZeros e
 * frmRoundToNDecimals (ESK 26.1.0).
 */
import { MAX_DIGITS, type Cell, type CellTransform } from "./cells";

/* ---------- Testo ↔ numeri ---------- */

export interface TextToNumberOptions {
  direction: "toNumber" | "toText";
  decimal: string;
  /** Può essere vuoto. */
  thousands: string;
}

const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/** Il numero letto e se la parte intera ha più cifre di quante Excel ne conservi. */
function readNumber(s: string, decimal: string, thousands: string): { value: number; tooLong: boolean } | null {
  let x = s.trim();
  let sign = 1;
  let scale = 1;
  // Segno davanti o in fondo (i gestionali esportano "123-"), simboli di valuta e percentuale
  x = x.replace(/[€$£]/g, "").trim();
  if (x.endsWith("%")) {
    scale = 0.01;
    x = x.slice(0, -1).trim();
  }
  const m = /^([-+]?)(.*?)([-+]?)$/s.exec(x)!;
  if (m[1] && m[3]) return null;
  if ((m[1] || m[3]) === "-") sign = -1;
  x = m[2].trim();
  // Lo spazio come separatore delle migliaia può essere anche quello unificatore
  if (/^\s$/.test(thousands)) x = x.replace(/[\u00a0\u202f]/g, thousands);
  const dec = decimal ? `(?:${esc(decimal)}(\\d*))?` : "()";
  const int = thousands ? `(\\d{1,3}(?:${esc(thousands)}\\d{3})+|\\d*)` : "(\\d*)";
  const n = new RegExp(`^${int}${dec}$`).exec(x);
  if (!n || (!n[1] && !n[2])) return null;
  const digits = thousands ? n[1].split(thousands).join("") : n[1];
  const value = Number(`${digits || "0"}.${n[2] || "0"}`);
  if (!Number.isFinite(value)) return null;
  const out = scale === 1 ? value : Number((value * scale).toPrecision(15));
  return { value: out === 0 ? 0 : sign * out, tooLong: digits.replace(/^0+/, "").length > MAX_DIGITS };
}

/**
 * Interpreta un testo come numero con i separatori indicati; null se non lo è.
 * Le migliaia devono essere raggruppate a tre cifre: "1.234" è un numero, "192.168.1.1" no.
 * Anche un codice con più di 15 cifre intere dà null: diventando numero perderebbe le ultime.
 * I decimali in eccesso invece si arrotondano, come quando si digita il numero in Excel.
 */
export function parseNumber(s: string, decimal: string, thousands: string): number | null {
  const n = readNumber(s, decimal, thousands);
  return n && !n.tooLong ? n.value : null;
}

/** La cella è un numero scritto come testo che resta testo perché ha troppe cifre. */
export function isTooLongNumber(cell: Cell, o: TextToNumberOptions): boolean {
  return o.direction === "toNumber" && typeof cell.value === "string" && !!readNumber(cell.value, o.decimal, o.thousands)?.tooLong;
}

export function textToNumberTransform(o: TextToNumberOptions): CellTransform {
  if (o.direction === "toText") return (cell) => (cell.isNumber ? { text: cell.text } : undefined);
  return (cell) => {
    if (typeof cell.value !== "string" || cell.isEmpty) return undefined;
    const n = parseNumber(cell.value, o.decimal, o.thousands);
    return n === null ? undefined : { number: n, numberFormat: "General" };
  };
}

/* ---------- Zeri iniziali ---------- */

export interface LeadingZerosOptions {
  digits: number;
  ignoreEmpty: boolean;
  /** Agisce solo sulle celle numeriche. */
  ignoreText: boolean;
}

export function addLeadingZeros(s: string, digits: number): string {
  const m = /^(-?)(.*)$/s.exec(s)!;
  // Il segno resta davanti agli zeri
  return m[1] + m[2].padStart(digits - m[1].length, "0");
}

export function leadingZerosTransform(o: LeadingZerosOptions): CellTransform {
  return (cell) => {
    if (cell.text === "" ? o.ignoreEmpty : o.ignoreText && !cell.isNumber) return undefined;
    return { text: addLeadingZeros(cell.text, o.digits), numberFormat: "@" };
  };
}

/* ---------- Arrotonda ---------- */

export type RoundMode = "standard" | "up" | "down" | "truncate";

export interface RoundOptions {
  mode: RoundMode;
  decimals: number;
  keepFormulas: boolean;
  /** Applica un formato con tanti decimali quanti quelli scelti (#,##0.00). */
  changeFormat: boolean;
}

/** Sposta la virgola di n posizioni senza errori di virgola mobile. */
function shift(x: number, n: number): number {
  const [m, e = "0"] = String(x).split("e");
  return Number(`${m}e${Number(e) + n}`);
}

/** Come ARROTONDA, ARROTONDA.PER.ECC, ARROTONDA.PER.DIF e TRONCA di Excel: lavora sul valore assoluto. */
export function roundNumber(x: number, decimals: number, mode: RoundMode): number {
  // Excel ragiona su 15 cifre significative: 0,1+0,2 vale 0,3 anche per eccesso
  const scaled = shift(Number(Math.abs(x).toPrecision(15)), decimals);
  const r = mode === "standard" ? Math.round(scaled) : mode === "up" ? Math.ceil(scaled) : Math.floor(scaled);
  const out = shift(r, -decimals);
  return x < 0 && out !== 0 ? -out : out;
}

const ROUND_FN: Record<RoundMode, string> = { standard: "ROUND", up: "ROUNDUP", down: "ROUNDDOWN", truncate: "TRUNC" };

export function decimalsFormat(decimals: number): string {
  return "#,##0" + (decimals > 0 ? "." + "0".repeat(decimals) : "");
}

export function roundTransform(o: RoundOptions): CellTransform {
  return (cell) => {
    if (!cell.isNumber || cell.isDate) return undefined;
    const fmt = o.changeFormat ? { numberFormat: decimalsFormat(o.decimals) } : {};
    if (cell.formula && o.keepFormulas) {
      return { formula: `=${ROUND_FN[o.mode]}(${cell.formula.slice(1)},${o.decimals})`, ...fmt };
    }
    return { number: roundNumber(cell.value as number, o.decimals, o.mode), ...fmt };
  };
}
