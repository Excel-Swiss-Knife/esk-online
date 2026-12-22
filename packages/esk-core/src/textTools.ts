/**
 * Strumenti di testo che lavorano cella per cella — porting di frmConvertCase, frmAccentedVowels,
 * frmAddBeforeAfter, frmExtractText (ExtractChars) e frmReplaceRemoveChars (ESK 26.1.0).
 * Le differenze intenzionali da VBA sono in docs/porting-notes.md.
 */
import { formulaString, looksNumeric, type CellTransform } from "./cells";

/* ---------- Converti maiuscole/minuscole ---------- */

export type CaseMode = "upper" | "lower" | "proper" | "first" | "invert";

export interface CaseOptions {
  mode: CaseMode;
  /** Solo con "proper": maiuscola anche dopo la punteggiatura (d'amato → D'Amato). */
  afterPunctuation: boolean;
  /** Racchiude le formule in UPPER/LOWER/PROPER; non vale per "first" e "invert". */
  keepFormulas: boolean;
}

export function convertCase(s: string, mode: CaseMode, afterPunctuation = false): string {
  switch (mode) {
    case "upper":
      return s.toUpperCase();
    case "lower":
      return s.toLowerCase();
    case "proper":
      return s
        .toLowerCase()
        .replace(afterPunctuation ? /(^|[^\p{L}])(\p{L})/gu : /(^|\s)(\p{L})/gu, (_, sep: string, ch: string) => sep + ch.toUpperCase());
    case "first":
      return s.slice(0, 1).toUpperCase() + s.slice(1).toLowerCase();
    case "invert":
      return [...s].map((ch) => (ch.toUpperCase() === ch ? ch.toLowerCase() : ch.toUpperCase())).join("");
  }
}

export function caseKeepsFormulas(mode: CaseMode): boolean {
  return mode === "upper" || mode === "lower" || mode === "proper";
}

export function caseTransform(o: CaseOptions): CellTransform {
  return (cell) => {
    if (typeof cell.value !== "string" || cell.isEmpty || looksNumeric(cell.value)) return undefined;
    if (cell.formula && o.keepFormulas && caseKeepsFormulas(o.mode)) {
      const fn = { upper: "UPPER", lower: "LOWER", proper: "PROPER" }[o.mode as "upper" | "lower" | "proper"];
      // Se il risultato è già giusto la formula non si tocca, così ripetere il comando non la racchiude due volte
      if (convertCase(cell.value, o.mode, true) === cell.value) return undefined;
      return { formula: `=${fn}(${cell.formula.slice(1)})` };
    }
    return convertCase(cell.value, o.mode, o.afterPunctuation);
  };
}

/* ---------- Vocali accentate ---------- */

export type AccentMode = "toApostrophe" | "toAccent" | "toPlain";

const ACCENTED: Record<string, string> = { a: "àáâãäå", e: "èéêë", i: "ìíîï", o: "òóôõöø", u: "ùúûü" };
const PLAIN = new Map<string, string>();
for (const [plain, list] of Object.entries(ACCENTED)) {
  for (const ch of list) {
    PLAIN.set(ch, plain);
    PLAIN.set(ch.toUpperCase(), plain.toUpperCase());
  }
}

export function convertAccents(s: string, mode: AccentMode): string {
  if (mode === "toAccent") {
    // Come in VBA si usa l'accento grave (perche' → perchè)
    return s.replace(/([aeiou])'/gi, (_, v: string) => {
      const acc = ACCENTED[v.toLowerCase()][0];
      return v === v.toLowerCase() ? acc : acc.toUpperCase();
    });
  }
  const suffix = mode === "toApostrophe" ? "'" : "";
  return [...s].map((ch) => (PLAIN.has(ch) ? PLAIN.get(ch) + suffix : ch)).join("");
}

export function accentTransform(mode: AccentMode): CellTransform {
  return (cell) => (typeof cell.value !== "string" || cell.isEmpty ? undefined : convertAccents(cell.value, mode));
}

/* ---------- Aggiungi testo ---------- */

export interface AddTextOptions {
  before: string;
  after: string;
  /** "none", dopo N caratteri oppure tra ciascun carattere. */
  middle: "none" | "position" | "between";
  middleText: string;
  position: number;
  ignoreEmpty: boolean;
  /** Usa CONCATENATE per mantenere le formule; non è possibile se si inserisce testo all'interno. */
  keepFormulas: boolean;
}

export function addText(s: string, o: AddTextOptions): string {
  let mid = s;
  if (o.middleText && o.middle === "position") mid = s.slice(0, o.position) + o.middleText + s.slice(o.position);
  else if (o.middleText && o.middle === "between") mid = [...s].join(o.middleText);
  return o.before + mid + o.after;
}

export function hasTextToAdd(o: AddTextOptions): boolean {
  return !!(o.before || o.after || (o.middle !== "none" && o.middleText));
}

export function addTextTransform(o: AddTextOptions): CellTransform {
  const inside = o.middle !== "none" && !!o.middleText;
  return (cell) => {
    if (!hasTextToAdd(o) || (cell.text === "" && o.ignoreEmpty)) return undefined;
    if (cell.formula && o.keepFormulas && !inside) {
      const parts = [cell.formula.slice(1)];
      if (o.before) parts.unshift(formulaString(o.before));
      if (o.after) parts.push(formulaString(o.after));
      return { formula: `=CONCATENATE(${parts.join(",")})` };
    }
    return addText(cell.text, o);
  };
}

/* ---------- Estrai caratteri ---------- */

export type ExtractMode = "left" | "right" | "mid" | "before" | "after" | "numbers" | "text";

export interface ExtractOptions {
  mode: ExtractMode;
  /** Numero di caratteri iniziali o finali. */
  count: number;
  from: number;
  /** Ultimo carattere compreso; null = fino alla fine. */
  to: number | null;
  match: string;
  /** Testo che separa i gruppi di cifre o di caratteri estratti. */
  separator: string;
}

export function extractText(s: string, o: ExtractOptions): string {
  switch (o.mode) {
    case "left":
      return s.slice(0, o.count);
    case "right":
      return o.count > 0 ? s.slice(-o.count) : "";
    case "mid":
      return s.slice(Math.max(1, o.from) - 1, o.to ?? undefined);
    case "before": {
      const p = o.match ? s.indexOf(o.match) : -1;
      return p < 0 ? s : s.slice(0, p);
    }
    case "after": {
      const p = o.match ? s.indexOf(o.match) : -1;
      return p < 0 ? s : s.slice(p + o.match.length);
    }
    case "numbers":
      return (s.match(/\d+/g) ?? []).join(o.separator);
    case "text":
      return (s.match(/\D+/g) ?? []).join(o.separator);
  }
}

export function extractNeedsMatch(mode: ExtractMode): boolean {
  return mode === "before" || mode === "after";
}

export function extractTransform(o: ExtractOptions): CellTransform {
  return (cell) => {
    if (cell.isEmpty) return undefined;
    const out = extractText(cell.text, o);
    // Le cifre estratte restano testo, come in VBA, così non si perdono gli zeri iniziali
    return o.mode === "numbers" ? { text: out } : out;
  };
}

/* ---------- Cancella/sostituisci caratteri ---------- */

/** I 256 caratteri del set ANSI (Windows-1252), nell'ordine di Chr(0..255). */
const CP1252_HIGH = "€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008dŽ\u008f\u0090‘’“”•–—˜™š›œ\u009džŸ";
export const ANSI_CHARS: string[] = Array.from({ length: 256 }, (_, i) =>
  i >= 128 && i < 160 ? CP1252_HIGH[i - 128] : String.fromCharCode(i),
);

export type CharGroup = "letters" | "digits" | "nonPrint" | "symbols";

export function charGroup(code: number): CharGroup {
  if ((code >= 65 && code <= 90) || (code >= 97 && code <= 122)) return "letters";
  if (code >= 48 && code <= 57) return "digits";
  if (code <= 31 || code === 127) return "nonPrint";
  return "symbols";
}

export function charCodesOf(group: CharGroup): number[] {
  return ANSI_CHARS.map((_, i) => i).filter((i) => charGroup(i) === group);
}

export interface ReplaceCharsOptions {
  /** Codici ANSI (0-255) da cancellare o sostituire. */
  codes: number[];
  /** Testo sostitutivo; "" = cancella. */
  replacement: string;
  /** Cancella anche tutto ciò che non è tra i 256 caratteri (emoji, altri alfabeti). */
  removeUnicode: boolean;
}

export function replaceCharsTransform(o: ReplaceCharsOptions): CellTransform {
  const selected = new Set(o.codes.map((c) => ANSI_CHARS[c]));
  const ansi = new Set(ANSI_CHARS);
  return (cell) => {
    if (cell.isEmpty) return undefined;
    let out = "";
    // Per code point, così un'emoji è un solo carattere
    for (const ch of cell.text) {
      if (selected.has(ch)) out += o.replacement;
      else if (!o.removeUnicode || ansi.has(ch)) out += ch;
    }
    return out;
  };
}
