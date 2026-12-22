/**
 * Dividi colonna — porting di frmSplitCol + SplitCol_Engine + SpecialTokens (ESK 26.1.0).
 *
 * Differenza intenzionale: in VBA, se il testo inizia con un delimitatore, il primo token vuoto
 * veniva sovrascritto dal successivo (";a;b" → "a","b"). Qui si comporta come in mezzo al testo
 * e come Testo in colonne di Excel (";a;b" → "","a","b"). Vedi docs/porting-notes.md.
 */
import { isEmpty, type CellValue, type CellWrite, type Matrix } from "./types";

/** Segnaposto dei caratteri speciali, come in SpecialTokens.bas. */
export const SPECIAL_TOKENS = {
  space: "{sp}",
  tab: "{TAB}",
  crlf: "{CRLF}",
} as const;
export type SpecialTokenKind = keyof typeof SPECIAL_TOKENS;

export function resolveSpecialTokens(s: string): string {
  return s
    .replaceAll("{sp}", " ")
    .replaceAll("{TAB}", "\t")
    // Nelle celle "a capo" (Alt+Invio) è il solo LF; planSplit porta a LF anche i CRLF dei dati
    .replaceAll("{CRLF}", "\n")
    .replaceAll("{CR}", "\n") // compatibilità con le versioni precedenti
    .replaceAll("{LF}", "\n");
}

/** Come in VBA, lo spazio digitato nella lista diventa {sp} per essere visibile. */
export function encodeDelimiterForList(s: string): string {
  return s.replaceAll(" ", "{sp}");
}

/** Ordina per lunghezza decrescente (stabile), così "--" vince su "-" a parità di posizione. */
export function sortByLenDesc(delims: string[]): string[] {
  return [...delims].sort((a, b) => b.length - a.length);
}

/**
 * Divide il testo usando più delimitatori. Se deleteDelims è false, il delimitatore resta
 * all'inizio del token che lo segue.
 * I delimitatori vanno passati già ordinati con sortByLenDesc.
 */
export function tokenize(text: string, delims: string[], deleteDelims: boolean): string[] {
  const active = delims.filter((d) => d.length > 0);
  const tokens: string[] = [];
  let tok = "";
  let pending = "";
  let i = 0;
  while (i < text.length) {
    let bestPos = -1;
    let bestDelim = "";
    for (const d of active) {
      const p = text.indexOf(d, i);
      if (p >= 0 && (bestPos < 0 || p < bestPos)) {
        bestPos = p;
        bestDelim = d;
        if (bestPos === i) break;
      }
    }
    if (bestPos < 0) {
      tok += text.slice(i);
      break;
    }
    tok += text.slice(i, bestPos);
    if (!deleteDelims && pending) {
      tok = pending + tok;
      pending = "";
    }
    tokens.push(tok);
    tok = "";
    if (!deleteDelims) pending = bestDelim;
    i = bestPos + bestDelim.length;
  }
  if (!deleteDelims && pending) tok = pending + tok;
  tokens.push(tok);
  return tokens;
}

export interface SplitOptions {
  /** Delimitatori come appaiono nella lista, con i segnaposto {sp}, {TAB}, {CRLF}. */
  delimiters: string[];
  /** Cancellare il testo di divisione. */
  deleteDelims: boolean;
  /** Mantenere una colonna col testo originale (i token partono dalla colonna successiva). */
  keepOriginal: boolean;
  /** Inserire colonne per ospitare i dati divisi. */
  insertCols: boolean;
  /** Sovrascrivere i dati esistenti (ignorato se insertCols). */
  overwrite: boolean;
}

export interface SplitPlan {
  /** Numero massimo di token in una riga (minimo 1). */
  tokensMax: number;
  /** Colonne da inserire a destra della colonna di origine (0 se insertCols è falso). */
  extraCols: number;
  /** Prima colonna di destinazione, relativa alla colonna di origine (0 o 1). */
  targetColOffset: number;
  /** Token per riga, già riempiti con "" fino a tokensMax. */
  tokens: string[][];
}

function cellToText(v: CellValue): string {
  return typeof v === "boolean" ? (v ? "VERO" : "FALSO") : String(v);
}

/**
 * @param column valori della colonna di origine (una colonna, righe × 1)
 * @param isError per riga, true se la cella contiene un errore (#N/D ecc.): resta vuota come in VBA
 */
export function planSplit(column: Matrix, opts: SplitOptions, isError: boolean[] = []): SplitPlan {
  const delims = sortByLenDesc(opts.delimiters.map(resolveSpecialTokens));
  const raw: string[][] = column.map((row, r) =>
    isError[r] ? [] : tokenize(cellToText(row[0] ?? "").replaceAll("\r\n", "\n"), delims, opts.deleteDelims),
  );
  const tokensMax = Math.max(1, ...raw.map((t) => t.length));
  const tokens = raw.map((t) => Array.from({ length: tokensMax }, (_, c) => t[c] ?? ""));
  const extraCols = opts.insertCols ? Math.max(0, opts.keepOriginal ? tokensMax : tokensMax - 1) : 0;
  return { tokensMax, extraCols, targetColOffset: opts.keepOriginal ? 1 : 0, tokens };
}

/**
 * Scritture nell'area di destinazione (righe × tokensMax, a partire da targetColOffset).
 * @param existing valori attuali dell'area di destinazione, servono solo se non si sovrascrive
 */
export function planSplitWrites(plan: SplitPlan, opts: SplitOptions, existing?: Matrix): CellWrite[] {
  const overwriteAll = opts.insertCols || opts.overwrite;
  const writes: CellWrite[] = [];
  plan.tokens.forEach((row, r) =>
    row.forEach((value, c) => {
      const isOriginalCol = !opts.keepOriginal && c === 0;
      if (overwriteAll || isOriginalCol || isEmpty(existing?.[r]?.[c])) {
        writes.push({ row: r, col: c, value });
      }
    }),
  );
  return writes;
}
