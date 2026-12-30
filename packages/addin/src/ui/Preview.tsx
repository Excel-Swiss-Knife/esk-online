/**
 * Anteprima dal vivo, uguale per tutti gli strumenti: legge i dati una volta sola e si ricalcola in memoria
 * a ogni opzione cambiata. Il foglio non viene mai toccato.
 */
import { useCallback, useEffect, useRef, useState, type ReactNode } from "react";
import { Button, Text, makeStyles, mergeClasses, tokens } from "@fluentui/react-components";
import type { CellsPreview, PreviewCell, PreviewPart, PreviewTable } from "@esk/core";
import { ToolError } from "../excel/errors";
import { MAX_CHECKED, countOccupied, loadPreview, type PreviewData } from "../excel/grid";
import { SHEET_COLS, SHEET_ROWS, cellFromAddress, cleanAddress, fullAddress, onContentChanged, usedRangeOfActiveSheet, type CellPosition, type TargetRange } from "../excel/range";
import { t } from "../i18n";
import { useStepEditing, useStyles } from "./common";

/** Attesa prima di rileggere il foglio, per non farlo a ogni passo mentre si trascina la selezione. */
const RELOAD_DELAY = 200;

/**
 * Dati letti dal foglio per l'anteprima. Si rileggono quando cambia una dipendenza o il contenuto del foglio;
 * `refresh` serve dopo l'esecuzione, per le versioni di Excel che non avvisano dei cambiamenti.
 * @param load restituisce null se non c'è nulla da leggere
 */
export function useLive<T>(load: () => Promise<T | null>, deps: unknown[]): { value: T | null; problem?: string; refresh: () => void } {
  const [state, setState] = useState<{ value: T | null; problem?: string }>({ value: null });
  const [version, setVersion] = useState(0);
  const refresh = useCallback(() => setVersion((v) => v + 1), []);
  useEffect(() => onContentChanged(refresh), [refresh]);
  const found = useRef(false);
  useEffect(() => {
    let alive = true;
    const timer = setTimeout(
      () =>
        void load()
          .then((value) => ({ value }))
          // Gli errori previsti dicono all'utente che cosa non va; gli altri, ad esempio mentre si scrive in una cella, si ignorano
          .catch((e: unknown) => ({ value: null, ...(e instanceof ToolError ? { problem: t(e.key, e.params) } : {}) }))
          .then((next) => {
            if (!alive) return;
            found.current ||= next.value !== null;
            setState(next);
          }),
      found.current ? RELOAD_DELAY : 0,
    );
    return () => {
      alive = false;
      clearTimeout(timer);
    };
  }, [...deps, version]);
  return { ...state, refresh };
}

interface PreviewDataOptions {
  wholeSheet?: boolean;
  ignoreHidden?: boolean;
  maxCells?: number;
  /** Legge tutto il foglio da A1, qualunque sia l'intervallo scelto. */
  fromTop?: boolean;
}

/** Dati dell'intervallo per l'anteprima. */
export function usePreviewData(target: TargetRange | null, o: PreviewDataOptions = {}) {
  const { wholeSheet = false, ignoreHidden = false, maxCells, fromTop = false } = o;
  const { value, refresh } = useLive<PreviewData>(async () => {
    const range = fromTop && (wholeSheet || target) ? await usedRangeOfActiveSheet("fromTop", wholeSheet ? undefined : target?.sheet) : wholeSheet ? await usedRangeOfActiveSheet() : target;
    return range ? loadPreview(range, ignoreHidden, maxCells) : null;
  }, [target, wholeSheet, ignoreHidden, maxCells, fromTop]);
  return { data: value, refresh };
}

/**
 * Destinazione del risultato e quante delle sue celle contengono già qualcosa.
 * @param text indirizzo scritto dall'utente, null se il risultato va altrove
 * @param size righe e colonne del risultato
 * @param sheet foglio della destinazione, se non può essere un altro
 */
export function useDestination(text: string | null, size: { rows: number; cols: number } | null, overwrite: boolean, sheet?: string): { cell: CellPosition | null; notes: string[] } {
  const { rows, cols } = size ?? { rows: 0, cols: 0 };
  const { value } = useLive(async () => {
    if (!text?.trim() || !rows || !cols) return null;
    const cell = await cellFromAddress(sheet === undefined ? text : fullAddress({ sheet, address: cleanAddress(text) }));
    const fits = cell.row + rows <= SHEET_ROWS && cell.col + cols <= SHEET_COLS;
    return { cell, occupied: fits && rows * cols <= MAX_CHECKED ? await countOccupied(cell.sheet, { row: cell.row, col: cell.col, rows, cols }) : 0 };
  }, [text, rows, cols, sheet]);
  if (!value) return { cell: null, notes: [] };
  return { cell: value.cell, notes: value.occupied ? [overwrite ? t("common.preview.willOverwrite", { count: value.occupied }) : t("join.occupied")] : [] };
}

/** Seme dei numeri casuali: finché non cambia, anteprima ed esecuzione danno lo stesso risultato. */
export function useSeed(): [number, () => void] {
  const next = () => Math.floor(Math.random() * 2 ** 32);
  const [seed, setSeed] = useState(next);
  return [seed, () => setSeed(next())];
}

export function ShuffleAgain({ onClick }: { onClick: () => void }) {
  return (
    <Button size="small" onClick={onClick}>
      {t("common.preview.again")}
    </Button>
  );
}

const border = `1px solid ${tokens.colorNeutralStroke2}`;

const useTableStyles = makeStyles({
  // Resta visibile in fondo al riquadro mentre si cambiano le opzioni più in alto
  panel: {
    position: "sticky",
    bottom: 0,
    zIndex: 3,
    backgroundColor: tokens.colorNeutralBackground1,
    paddingBottom: tokens.spacingVerticalS,
    "@media (max-height: 480px)": { position: "static" },
  },
  scroll: { maxHeight: "min(240px, 28vh)", overflow: "auto", border },
  code: { margin: 0, padding: "4px 6px", fontFamily: tokens.fontFamilyMonospace, fontSize: tokens.fontSizeBase200, lineHeight: tokens.lineHeightBase200, whiteSpace: "pre" },
  // Con border-collapse i bordi delle celle fisse sparirebbero scorrendo
  table: { borderCollapse: "separate", borderSpacing: 0, fontSize: tokens.fontSizeBase200, lineHeight: tokens.lineHeightBase200 },
  beforeAfter: { width: "100%", tableLayout: "fixed" },
  cell: { textAlign: "left", verticalAlign: "top", padding: "2px 6px", borderRight: border, borderBottom: border, minWidth: "24px" },
  head: { position: "sticky", top: 0, zIndex: 1, backgroundColor: tokens.colorNeutralBackground3, fontWeight: tokens.fontWeightSemibold, whiteSpace: "nowrap" },
  corner: { left: 0, zIndex: 2 },
  label: { position: "sticky", left: 0, backgroundColor: tokens.colorNeutralBackground3, color: tokens.colorNeutralForeground3, fontWeight: tokens.fontWeightRegular, whiteSpace: "nowrap" },
  labelWidth: { width: "52px" },
  wrap: { whiteSpace: "pre-wrap", overflowWrap: "anywhere" },
  oneLine: { whiteSpace: "pre", overflow: "hidden", textOverflow: "ellipsis", maxWidth: "150px" },
  source: { backgroundColor: tokens.colorNeutralBackground2 },
  group: { borderTop: `2px solid ${tokens.colorNeutralStroke1}` },
  key: { color: tokens.colorBrandForeground1 },
  gone: { textDecorationLine: "line-through", color: tokens.colorPaletteRedForeground1, backgroundColor: tokens.colorPaletteRedBackground1 },
  removed: { backgroundColor: tokens.colorPaletteRedBackground2, color: tokens.colorPaletteRedForeground2, textDecorationLine: "none", borderRadius: "2px" },
  added: { backgroundColor: tokens.colorPaletteGreenBackground2, color: tokens.colorPaletteGreenForeground2, textDecorationLine: "none", borderRadius: "2px" },
  kept: { color: tokens.colorNeutralForeground3, fontStyle: "italic", backgroundColor: tokens.colorPaletteYellowBackground1 },
  new: { backgroundColor: tokens.colorPaletteGreenBackground1 },
  moved: { backgroundColor: tokens.colorBrandBackground2 },
  title: { display: "flex", alignItems: "center", justifyContent: "space-between" },
  overwritten: { backgroundColor: tokens.colorPaletteYellowBackground2 },
  note: { color: tokens.colorNeutralForeground3 },
  warning: { color: tokens.colorPaletteDarkOrangeForeground1 },
});

/** Gli spazi e gli a capo tolti o aggiunti non si vedrebbero: si mostrano con un segno. */
const visibleBlanks = (s: string) => s.replace(/[ \u00a0]/g, "·").replace(/\t/g, "→").replace(/\r?\n/g, "↵\n").replace(/[\x00-\x08\x0b-\x1f]/g, "¤");

function Parts({ parts }: { parts: PreviewPart[] }) {
  const s = useTableStyles();
  return parts.map((p, i) =>
    p.mark === "removed" ? (
      <del key={i} className={s.removed}>
        {visibleBlanks(p.text)}
      </del>
    ) : p.mark === "added" ? (
      <ins key={i} className={s.added}>
        {visibleBlanks(p.text)}
      </ins>
    ) : (
      p.text
    ),
  );
}

/** Testo nero o bianco, secondo quale si legge meglio sul colore scelto. */
function fillStyle(fill?: string) {
  if (!fill) return undefined;
  const n = parseInt(fill.slice(1), 16);
  const lum = 0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255);
  return { backgroundColor: fill, color: lum > 140 ? "#000000" : "#FFFFFF" };
}

function cellTitle(c: PreviewCell): string {
  const text = c.parts.map((p) => p.text).join("");
  return c.state === "kept" || c.state === "overwritten" ? `${text}\n${t(`common.preview.${c.state}`)}` : text;
}

function Table({ table, beforeAfter }: { table: PreviewTable; beforeAfter?: boolean }) {
  const s = useTableStyles();
  return (
    // tabIndex: l'area si deve poter scorrere anche da tastiera
    <div className={s.scroll} tabIndex={0} role="region" aria-label={t("common.preview")}>
      <table className={mergeClasses(s.table, beforeAfter && s.beforeAfter)}>
        <thead>
          <tr>
            <th className={mergeClasses(s.cell, s.head, s.corner, beforeAfter && s.labelWidth)} />
            {table.columns.map((c, i) => (
              <th key={i} className={mergeClasses(s.cell, s.head, !beforeAfter && s.oneLine, c.kind === "key" && s.key, c.removed && s.gone)} title={c.label}>
                {beforeAfter ? t(c.kind === "before" ? "common.before" : "common.after") : c.label}
                {!beforeAfter && c.kind === "before" && ` (${t("common.before").toLowerCase()})`}
                {c.kind === "new" && ` (${t("common.preview.newColumn")})`}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {table.rows.map((r, i) => {
            const separator = r.groupStart && i > 0 && s.group;
            return (
              <tr key={r.label}>
                <th scope="row" className={mergeClasses(s.cell, s.label, separator)} aria-label={r.removed ? `${r.label} ${t("common.preview.removed")}` : undefined}>
                  {r.label}
                </th>
                {r.cells.map((c, j) => (
                  <td
                    key={j}
                    title={cellTitle(c)}
                    style={fillStyle(c.fill)}
                    className={mergeClasses(
                      s.cell,
                      beforeAfter ? s.wrap : s.oneLine,
                      !beforeAfter && table.columns[j].kind === "before" && s.source,
                      r.removed && s.gone,
                      c.state && s[c.state],
                      separator,
                    )}
                  >
                    <Parts parts={c.parts} />
                  </td>
                ))}
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}

export interface PreviewPanelProps {
  data: PreviewData | null;
  /** Manca finché i dati non sono pronti. */
  table?: PreviewTable;
  /** Codice o testo da mostrare al posto della tabella. */
  code?: string;
  /** Che cosa succederà, una frase per riga. */
  summary: string[];
  /** Il riepilogo segnala dati che si perderebbero. */
  warning?: boolean;
  /** Comando accanto al titolo. */
  action?: ReactNode;
  /** Che cosa manca per poter eseguire: sostituisce l'anteprima. */
  problem?: string;
  /** Tabella a due colonne, prima e dopo, con una riga per cella. */
  beforeAfter?: boolean;
}

export function PreviewPanel({ data, table, code, summary, warning, action, problem, beforeAfter }: PreviewPanelProps) {
  const form = useStyles();
  const s = useTableStyles();
  if (useStepEditing() || (!problem && !table && !code)) return null;
  return (
    <div className={mergeClasses(form.section, s.panel)}>
      <div className={s.title}>
        <Text weight="semibold">{t("common.preview")}</Text>
        {!problem && action}
      </div>
      {problem ? (
        <Text size={200}>{problem}</Text>
      ) : (
        <>
          {summary.map((line, i) => (
            <Text key={i} size={200} className={warning && i === summary.length - 1 ? s.warning : undefined}>
              {line}
            </Text>
          ))}
          {!!code && (
            <pre className={mergeClasses(s.scroll, s.code)} tabIndex={0} role="region" aria-label={t("common.preview")}>
              {code}
            </pre>
          )}
          {!!table?.rows.length && <Table table={table} beforeAfter={beforeAfter} />}
          {!!table?.more && (
            <Text size={200} className={s.note}>
              {t("common.preview.more", { count: table.more })}
            </Text>
          )}
          {data?.onlyRows !== undefined && (
            <Text size={200} className={s.note}>
              {t("common.preview.onlyRows", { count: data.onlyRows })}
            </Text>
          )}
        </>
      )}
    </div>
  );
}

/** Anteprima degli strumenti che cambiano una cella alla volta. */
export function CellsPreviewPanel({ data, preview, problem }: { data: PreviewData | null; preview: CellsPreview | null; problem?: string }) {
  const summary = preview
    ? [
        preview.changed ? t("common.preview.changed", { count: preview.changed }) : t("common.nothingToDo"),
        ...(preview.lostFormulas ? [t("common.preview.lostFormulas", { count: preview.lostFormulas })] : []),
      ]
    : [];
  return <PreviewPanel data={data} table={preview?.table} summary={summary} warning={!!preview?.lostFormulas} problem={problem} beforeAfter />;
}
