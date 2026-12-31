/**
 * Elimina spazi — porting di frmTrimSpaces (ESK 26.1.0).
 *
 * Differenze intenzionali rispetto a VBA, documentate in docs/porting-notes.md:
 * - "Spazi eccessivi all'interno" comprime tutte le sequenze, non solo la prima di ogni coppia
 *   (in VBA "a  b  c" diventava "a b  c").
 * - Il testo che sembra un numero (" 12 ") viene ripulito; in VBA IsNumeric lo saltava.
 * - Si scrivono solo le celle che cambiano: le formule non vengono mai sostituite se il risultato
 *   è già pulito, e una formula già racchiusa in TRIM non viene racchiusa di nuovo.
 */
import { isFragileCode, type Grid } from "./cells";
import type { CellValue, CellWrite, Matrix } from "./types";

export type TrimMode = "all" | "custom";

export interface TrimOptions {
  /** "all" = spazi iniziali, finali ed eccessivi, come la funzione ANNULLA.SPAZI di Excel. */
  mode: TrimMode;
  /** Solo con mode "custom". */
  leading?: boolean;
  trailing?: boolean;
  inside?: boolean;
  /** Solo con mode "all": le formule restano formule, racchiuse in TRIM(). */
  keepFormulas?: boolean;
}

/** Equivalente di WorksheetFunction.Trim: toglie gli spazi (carattere 32) ai lati e comprime quelli interni. */
export function excelTrim(s: string): string {
  return s.replace(/^ +| +$/g, "").replace(/ {2,}/g, " ");
}

/** LTrim e RTrim di VBA tolgono solo il carattere 32. */
export function vbaLTrim(s: string): string {
  return s.replace(/^ +/, "");
}
export function vbaRTrim(s: string): string {
  return s.replace(/ +$/, "");
}

/** Comprime in un solo spazio le sequenze di 2+ spazi bianchi tra due caratteri non bianchi. */
export function collapseInside(s: string): string {
  return s.replace(/(?<=\S)[ \t\n\r\f\v]{2,}(?=\S)/g, " ");
}

export function trimText(s: string, opts: TrimOptions): string {
  if (opts.mode === "all") return excelTrim(s);
  let out = s;
  if (opts.leading) out = vbaLTrim(out);
  if (opts.trailing) out = vbaRTrim(out);
  if (opts.inside) out = collapseInside(out);
  return out;
}

export function hasAnyTrimOption(opts: TrimOptions): boolean {
  return opts.mode === "all" || !!(opts.leading || opts.trailing || opts.inside);
}

const TRIM_WRAPPED = /^=\s*(TRIM|ANNULLA\.SPAZI)\(/i;

/** Un testo come "-abc" o "=x" sarebbe letto da Excel come formula: si antepone l'apostrofo. */
const FORMULA_LIKE = /^(=|@|[+-](?![\d.,]+$))/;

/**
 * Calcola le scritture necessarie per un intervallo.
 * @param values  `Range.values`
 * @param formulas `Range.formulas` (stessa forma); per le costanti contiene il valore stesso.
 * @param hidden  celle nascoste da saltare ("Ignora le celle nascoste")
 */
export function planTrim(values: Matrix, formulas: Matrix<CellValue>, opts: TrimOptions, hidden?: Grid["hidden"]): CellWrite[] {
  const writes: CellWrite[] = [];
  if (!hasAnyTrimOption(opts)) return writes;
  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    for (let c = 0; c < row.length; c++) {
      const v = row[c];
      if (typeof v !== "string" || v === "" || hidden?.(r, c)) continue;
      const trimmed = trimText(v, opts);
      if (trimmed === v) continue;
      const f = formulas[r]?.[c];
      const isFormula = typeof f === "string" && f.startsWith("=") && f !== v;
      if (isFormula && opts.mode === "all" && opts.keepFormulas) {
        if (TRIM_WRAPPED.test(f)) continue;
        writes.push({ row: r, col: c, formula: `=TRIM(${f.slice(1)})` });
      } else {
        writes.push({ row: r, col: c, value: FORMULA_LIKE.test(trimmed) || isFragileCode(trimmed) ? `'${trimmed}` : trimmed });
      }
    }
  }
  return writes;
}
