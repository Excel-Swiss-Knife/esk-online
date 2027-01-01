/** Strumenti sulle formule: Aggiungi SE.ERRORE, Sostituisci il risultato delle formule, Percentuali in numeri. */
import { formulaString, type CellTransform } from "./cells";

/** Valore digitato dall'utente come si scrive in una formula: numero, VERO/FALSO o testo tra virgolette. */
export function formulaValue(s: string): string {
  const x = s.trim();
  if (/^-?\d+([.,]\d+)?$/.test(x)) return x.replace(",", ".");
  if (/^(vero|true)$/i.test(x)) return "TRUE";
  if (/^(falso|false)$/i.test(x)) return "FALSE";
  return formulaString(s);
}

/** La formula è una sola chiamata a `fn`, dall'inizio alla fine: =IFERROR(…) ma non =IFERROR(…)+1. */
export function isCallOf(fn: string, formula: string): boolean {
  const start = `=${fn}(`;
  if (!formula.toUpperCase().startsWith(start)) return false;
  // Si tolgono testi e nomi di fogli, che possono contenere parentesi
  const s = formula.slice(start.length).replace(/"[^"]*"|'[^']*'/g, "");
  let depth = 1;
  for (let i = 0; i < s.length; i++) {
    if (s[i] === "(") depth++;
    else if (s[i] === ")" && --depth === 0) return i === s.length - 1;
  }
  return false;
}

export interface IfErrorOptions {
  value: string;
}

export function ifErrorTransform(o: IfErrorOptions): CellTransform {
  return ({ formula }) => (!formula || isCallOf("IFERROR", formula) ? undefined : { formula: `=IFERROR(${formula.slice(1)},${formulaValue(o.value)})` });
}

export interface ReplaceResultOptions {
  /** Risultato da sostituire; vuoto = formule che danno risultato vuoto. */
  result: string;
  value: string;
}

export function replaceResultTransform(o: ReplaceResultOptions): CellTransform {
  const result = formulaValue(o.result);
  const value = formulaValue(o.value);
  // Il confronto lega meno degli altri operatori: servono le parentesi solo se la formula ne contiene già uno
  const wrap = (f: string) => `=IF(${/[<>=]/.test(f) ? `(${f})` : f}=${result},${value},${f})`;
  return ({ formula }) => {
    if (!formula) return undefined;
    const f = formula.slice(1);
    const tail = `=${result},${value},`;
    // Già sostituita con le stesse impostazioni
    for (let i = f.indexOf(tail); i >= 0; i = f.indexOf(tail, i + 1)) if (wrap(f.slice(i + tail.length, -1)) === formula) return undefined;
    return { formula: wrap(f) };
  };
}

export interface PercentOptions {
  keepFormulas: boolean;
}

/** 7% → 7, senza il formato percentuale. */
export function percentTransform(o: PercentOptions): CellTransform {
  return (cell) => {
    if (!cell.isPercent) return undefined;
    if (cell.formula && o.keepFormulas) return { formula: `=(${cell.formula.slice(1)})*100`, numberFormat: "General" };
    // Excel ragiona su 15 cifre significative: 0,07 × 100 deve dare 7
    return { number: Number(((cell.value as number) * 100).toPrecision(15)), numberFormat: "General" };
  };
}
