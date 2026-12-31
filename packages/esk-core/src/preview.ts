/**
 * Anteprima degli strumenti: una piccola tabella con il risultato, calcolata in memoria senza toccare il foglio.
 * Ogni strumento ha la sua funzione build…, che usa la stessa logica dell'esecuzione; il riquadro disegna
 * qualunque PreviewTable allo stesso modo.
 */
import { columnLetter, rectText } from "./address";
import { readCell, type CellChange, type Grid } from "./cells";
import { planHighlight, rowsToProcess, type DuplicateAction, type DuplicateRowsReport, findDuplicateRows, type DuplicateRowsOptions } from "./duplicates";
import { planSplit, resolveSpecialTokens, sortByLenDesc, tokenize, type SplitOptions, type SplitPlan } from "./splitColumn";
import { planTrim, trimText, type TrimOptions } from "./trim";
import { isEmpty, type Matrix } from "./types";

/** Un pezzo di testo: tolto, aggiunto o (senza mark) invariato. */
export interface PreviewPart {
  text: string;
  mark?: "removed" | "added";
}

export interface PreviewCell {
  parts: PreviewPart[];
  /** Colore di riempimento che la cella avrà. */
  fill?: string;
  /**
   * "kept" e "overwritten": la cella contiene già un dato, che resta com'è oppure verrà sovrascritto;
   * "new": cella inserita; "moved": il contenuto arriva da un'altra cella; "gone": il contenuto sparirà.
   */
  state?: "kept" | "overwritten" | "new" | "moved" | "gone";
}

export interface PreviewColumn {
  label: string;
  kind?: "before" | "after" | "new" | "key";
  /** La colonna verrà svuotata o eliminata. */
  removed?: boolean;
}

export interface PreviewRow {
  /** Numero di riga o indirizzo nel foglio. */
  label: string;
  cells: PreviewCell[];
  /** La riga verrà svuotata o eliminata. */
  removed?: boolean;
  /** Prima riga di un gruppo, da separare dalle precedenti. */
  groupStart?: boolean;
}

export interface PreviewTable {
  columns: PreviewColumn[];
  rows: PreviewRow[];
  /** Righe dell'anteprima che non sono in elenco. */
  more: number;
}

/** Posizione nel foglio della prima cella dei dati. */
export interface PreviewOrigin {
  row: number;
  col: number;
}

export const PREVIEW_ROWS = 50;
export const PREVIEW_COLS = 12;
const MAX_TEXT = 300;
/** Oltre questo prodotto di lunghezze il confronto carattere per carattere non vale il tempo che richiede. */
const MAX_DIFF = 40000;

const plain = (text: string): PreviewCell => ({ parts: text ? [{ text }] : [] });

/** Unisce i pezzi vicini dello stesso tipo e accorcia i testi molto lunghi. */
export function compactParts(parts: PreviewPart[]): PreviewPart[] {
  const out: PreviewPart[] = [];
  let left = MAX_TEXT;
  for (const p of parts) {
    if (!p.text) continue;
    if (left <= 0) {
      out.push({ text: "…" });
      break;
    }
    const text = p.text.slice(0, left);
    left -= p.text.length;
    const last = out[out.length - 1];
    if (last && last.mark === p.mark) last.text += text;
    else out.push(p.mark ? { text, mark: p.mark } : { text });
    if (left < 0) {
      out.push({ text: "…" });
      break;
    }
  }
  return out;
}

/** Confronta due testi e segna che cosa sparisce dal primo e che cosa compare nel secondo. */
export function diffParts(before: string, after: string): { before: PreviewPart[]; after: PreviewPart[] } {
  let start = 0;
  while (start < before.length && start < after.length && before[start] === after[start]) start++;
  let end = 0;
  while (end < before.length - start && end < after.length - start && before[before.length - 1 - end] === after[after.length - 1 - end]) end++;
  const a = before.slice(start, before.length - end);
  const b = after.slice(start, after.length - end);
  let midA: PreviewPart[] = [{ text: a, mark: "removed" }];
  let midB: PreviewPart[] = [{ text: b, mark: "added" }];

  if (a && b && a.length * b.length <= MAX_DIFF) {
    // Sottosequenza comune più lunga: len[i][j] riguarda a[i…] e b[j…]
    const len = Array.from({ length: a.length + 1 }, () => new Uint16Array(b.length + 1));
    for (let i = a.length - 1; i >= 0; i--) {
      for (let j = b.length - 1; j >= 0; j--) len[i][j] = a[i] === b[j] ? len[i + 1][j + 1] + 1 : Math.max(len[i + 1][j], len[i][j + 1]);
    }
    // Se i testi hanno poco in comune, evidenziare lettere sparse confonde: meglio segnarli per intero
    if (len[0][0] * 2 >= Math.min(a.length, b.length)) {
      midA = [];
      midB = [];
      let i = 0;
      let j = 0;
      while (i < a.length || j < b.length) {
        if (i < a.length && j < b.length && a[i] === b[j]) {
          midA.push({ text: a[i++] });
          midB.push({ text: b[j++] });
        } else if (j >= b.length || (i < a.length && len[i + 1][j] >= len[i][j + 1])) midA.push({ text: a[i++], mark: "removed" });
        else midB.push({ text: b[j++], mark: "added" });
      }
    }
  }
  const wrap = (mid: PreviewPart[]) => compactParts([{ text: before.slice(0, start) }, ...mid, { text: end ? before.slice(-end) : "" }]);
  return { before: wrap(midA), after: wrap(midB) };
}

export interface CellsPreview {
  table: PreviewTable;
  /** Celle che cambiano. */
  changed: number;
  /** Formule sostituite dal loro valore. */
  lostFormulas: number;
}

/** Strumenti che trasformano una cella alla volta: elenco delle celle che cambiano, prima e dopo. */
export function buildCellsPreview(grid: Grid, changes: CellChange[], origin: PreviewOrigin): CellsPreview {
  const shown = changes.slice(0, PREVIEW_ROWS);
  return {
    changed: changes.length,
    lostFormulas: changes.filter((c) => c.value !== undefined && readCell(grid, c.row, c.col).formula).length,
    table: {
      columns: [
        { label: "", kind: "before" },
        { label: "", kind: "after" },
      ],
      rows: shown.map((c) => {
        const d = diffParts(c.before, c.after);
        return {
          label: rectText({ row: origin.row + c.row, col: origin.col + c.col, rows: 1, cols: 1 }),
          cells: [{ parts: d.before }, { parts: d.after }],
        };
      }),
      more: changes.length - shown.length,
    },
  };
}

/** Le scritture di Elimina spazi con il testo prima e dopo. */
export function trimChanges(grid: Grid, opts: TrimOptions): CellChange[] {
  return planTrim(grid.values, grid.formulas ?? grid.values, opts, grid.hidden).map((w) => {
    const value = String(grid.values[w.row][w.col]);
    return w.formula === undefined
      ? { ...w, before: value, after: trimText(value, opts) }
      : { ...w, before: String(grid.formulas?.[w.row][w.col]), after: w.formula };
  });
}

/** Testo visualizzato, tranne quando la colonna è troppo stretta e mostra ####. */
export function shownText(grid: Grid, r: number, c: number): string {
  const text = grid.text?.[r]?.[c];
  return text !== undefined && !/^#+$/.test(text) ? text : readCell(grid, r, c).text;
}

export interface SplitPreview {
  table: PreviewTable;
  /** Colonne occupate dal risultato. */
  firstCol: string;
  lastCol: string;
  cols: number;
  insertedCols: number;
  /** Celle già piene che verranno sovrascritte. */
  overwritten: number;
  /** Pezzi di testo che non si scrivono perché la cella è già piena. */
  skipped: number;
}

export function planSplitPreview(grid: Grid, opts: SplitOptions): SplitPlan {
  return planSplit(grid.values, opts, grid.errors?.map((r) => r[0]));
}

/** @param existing valori attuali dell'area di destinazione, se non si inseriscono colonne */
export function buildSplitPreview(grid: Grid, plan: SplitPlan, opts: SplitOptions, origin: PreviewOrigin, existing?: Matrix): SplitPreview {
  const first = origin.col + plan.targetColOffset;
  const delims = sortByLenDesc(opts.delimiters.map(resolveSpecialTokens));
  let overwritten = 0;
  let skipped = 0;

  /** Dato già presente nella cella di destinazione, se non è quella del testo da dividere. */
  const occupant = (r: number, c: number) => {
    if (opts.insertCols || (!opts.keepOriginal && c === 0)) return undefined;
    const v = existing?.[r]?.[c];
    return isEmpty(v) ? undefined : v;
  };
  plan.tokens.forEach((tokens, r) =>
    tokens.forEach((token, c) => {
      if (occupant(r, c) === undefined) return;
      if (opts.overwrite) overwritten++;
      else if (token !== "") skipped++;
    }),
  );

  /** Testo di partenza con i separatori che spariscono: si ricavano dividendo con e senza conservarli. */
  const source = (r: number): PreviewCell => {
    if (grid.errors?.[r]?.[0]) return plain(shownText(grid, r, 0));
    const value = grid.values[r][0] ?? "";
    const text = (typeof value === "boolean" ? shownText(grid, r, 0) : String(value)).replaceAll("\r\n", "\n");
    if (!opts.deleteDelims) return { parts: compactParts([{ text }]) };
    const clean = tokenize(text, delims, true);
    return {
      parts: compactParts(
        tokenize(text, delims, false).flatMap((kept, i): PreviewPart[] => {
          const cut = kept.length - clean[i].length;
          return [{ text: kept.slice(0, cut), mark: "removed" }, { text: kept.slice(cut) }];
        }),
      ),
    };
  };

  const cols = Math.min(plan.tokensMax, PREVIEW_COLS);
  const rows = plan.tokens.slice(0, PREVIEW_ROWS).map((tokens, r): PreviewRow => ({
    label: String(origin.row + r + 1),
    cells: [
      source(r),
      ...tokens.slice(0, cols).map((token, c): PreviewCell => {
        const old = occupant(r, c);
        if (old === undefined) return { parts: compactParts([{ text: token }]) };
        return opts.overwrite ? { parts: compactParts([{ text: token }]), state: "overwritten" } : { parts: compactParts([{ text: String(old) }]), state: "kept" };
      }),
    ],
  }));
  return {
    table: {
      columns: [
        { label: columnLetter(origin.col), kind: "before" },
        ...Array.from({ length: cols }, (_, c): PreviewColumn => ({
          label: columnLetter(first + c),
          kind: opts.insertCols && plan.targetColOffset + c > 0 ? "new" : "after",
        })),
      ],
      rows,
      more: plan.tokens.length - rows.length,
    },
    firstCol: columnLetter(first),
    lastCol: columnLetter(first + plan.tokensMax - 1),
    cols: plan.tokensMax,
    insertedCols: plan.extraCols,
    overwritten,
    skipped,
  };
}

export interface DuplicatesPreviewOptions extends DuplicateRowsOptions {
  action: DuplicateAction;
  keepFirst: boolean;
  differentColors: boolean;
  color: string;
}

export interface DuplicatesPreview {
  table: PreviewTable;
  report: DuplicateRowsReport;
  /** Righe evidenziate, svuotate o eliminate. */
  affected: number;
  /** Di queste, quante sono completamente vuote: anche le righe vuote sono uguali tra loro. */
  empty: number;
}

/** Righe duplicate: ogni gruppo con l'originale seguito dai suoi duplicati, come diventeranno. */
export function buildDuplicateRowsPreview(grid: Grid, opts: DuplicatesPreviewOptions, origin: PreviewOrigin): DuplicatesPreview {
  const result = findDuplicateRows(grid.values, opts);
  const fills = new Map(opts.action === "highlight" ? planHighlight(result, opts).map((h) => [h.row, h.color]) : []);
  const removed = new Set(opts.action === "clear" || opts.action === "delete" ? rowsToProcess(result, opts.keepFirst) : []);

  // Con molte colonne hanno la precedenza quelle confrontate, sempre nell'ordine del foglio
  const all = Array.from({ length: grid.values[0]?.length ?? 0 }, (_, c) => c);
  const compared = new Set(opts.columns);
  const cols = [...all.filter((c) => compared.has(c)), ...all.filter((c) => !compared.has(c))].slice(0, PREVIEW_COLS).sort((a, b) => a - b);

  const lines = result.groups.filter((g) => g.qualified).flatMap((g) => [g.first, ...g.dupes].map((row, i) => ({ row, groupStart: i === 0 })));
  const rows = lines.slice(0, PREVIEW_ROWS).map(({ row, groupStart }): PreviewRow => {
    const fill = fills.get(row);
    return {
      label: String(origin.row + row + 1),
      groupStart,
      removed: removed.has(row),
      cells: cols.map((c) => ({ parts: compactParts([{ text: shownText(grid, row, c) }]), ...(fill ? { fill } : {}) })),
    };
  });
  return {
    table: {
      columns: cols.map((c) => ({
        label: (opts.hasHeader && shownText(grid, 0, c)) || columnLetter(origin.col + c),
        ...(compared.has(c) ? { kind: "key" as const } : {}),
      })),
      rows,
      more: lines.length - rows.length,
    },
    report: result.report,
    affected: fills.size + removed.size,
    empty: [...fills.keys(), ...removed].filter((r) => grid.values[r].every(isEmpty)).length,
  };
}
