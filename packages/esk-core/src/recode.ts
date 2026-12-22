/**
 * Ricodifica (sostituzioni multiple) — porting di frmRecode (ESK 26.1.0).
 * Le sostituzioni sono simultanee: "3 → 4" e "4 → 3" insieme scambiano i valori.
 */
import type { CellTransform } from "./cells";

export interface Substitution {
  /** Con i segnaposto {SP}, {null}, {CR}, {TAB}, come appare nell'elenco. */
  from: string;
  to: string;
}

export interface RecodeOptions {
  subs: Substitution[];
  wholeCell: boolean;
  caseSensitive: boolean;
}

export function resolvePlaceholders(s: string): string {
  return s
    .replaceAll("{SP}", " ")
    .replaceAll("{null}", "")
    .replaceAll("{CR}", "\n")
    .replaceAll("{TAB}", "\t");
}

export function recodeTransform(o: RecodeOptions): CellTransform {
  const fold = (s: string) => (o.caseSensitive ? s : s.toLowerCase());
  const subs = o.subs.map((s) => ({ from: fold(resolvePlaceholders(s.from)).replaceAll("\r\n", "\n"), to: resolvePlaceholders(s.to) }));

  if (o.wholeCell) {
    const map = new Map<string, string>();
    for (const s of subs) if (!map.has(s.from)) map.set(s.from, s.to); // vince la prima, come in VBA
    return (cell) => map.get(fold(cell.text).replaceAll("\r\n", "\n"));
  }

  const patterns = subs
    .filter((s) => s.from !== "")
    .map((s) => ({ re: new RegExp(s.from.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), o.caseSensitive ? "g" : "gi"), to: s.to }));
  return (cell) => {
    if (cell.isEmpty || !patterns.length) return undefined;
    // Ogni sostituzione lavora solo sulle parti non ancora sostituite
    let parts: Array<{ s: string; done: boolean }> = [{ s: cell.text, done: false }];
    let changed = false;
    for (const { re, to } of patterns) {
      parts = parts.flatMap((p) => {
        if (p.done) return [p];
        const pieces = p.s.split(re);
        if (pieces.length === 1) return [p];
        changed = true;
        return pieces.flatMap((s, i) => (i ? [{ s: to, done: true }, { s, done: false }] : [{ s, done: false }]));
      });
    }
    return changed ? parts.map((p) => p.s).join("") : undefined;
  };
}

const FILE_SEP = "<-esk_replace->";

/** Contenuto di un file .sub, compatibile con ESK desktop. */
export function serializeSubs(subs: Substitution[]): string {
  return subs.map((s) => `${s.from}${FILE_SEP}${s.to}\r\n`).join("");
}

/** Legge un file .sub e lo aggiunge all'elenco, saltando i valori di partenza già presenti. */
export function mergeSubsFile(existing: Substitution[], content: string): Substitution[] {
  const out = [...existing];
  for (const line of content.split(/\r?\n/)) {
    const p = line.indexOf(FILE_SEP);
    if (p < 0) continue;
    const from = line.slice(0, p);
    if (!out.some((s) => s.from === from)) out.push({ from, to: line.slice(p + FILE_SEP.length) });
  }
  return out;
}
