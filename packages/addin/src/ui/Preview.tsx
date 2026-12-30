/**
 * Anteprima dal vivo, uguale per tutti gli strumenti: legge i dati una volta sola e si ricalcola in memoria
 * a ogni opzione cambiata. Il foglio non viene mai toccato.
 */
import { useCallback, useEffect, useRef, useState } from "react";
import { Text, makeStyles, mergeClasses, tokens } from "@fluentui/react-components";
import type { CellsPreview, PreviewCell, PreviewPart, PreviewTable } from "@esk/core";
import { loadPreview, type PreviewData } from "../excel/grid";
import { onContentChanged, usedRangeOfActiveSheet, type TargetRange } from "../excel/range";
import { t } from "../i18n";
import { useStyles } from "./common";

/** Attesa prima di rileggere il foglio, per non farlo a ogni passo mentre si trascina la selezione. */
const RELOAD_DELAY = 200;

/**
 * Dati dell'intervallo per l'anteprima. Si rileggono quando cambiano l'intervallo o il contenuto del foglio;
 * `refresh` serve dopo l'esecuzione, per le versioni di Excel che non avvisano dei cambiamenti.
 */
export function usePreviewData(target: TargetRange | null, o: { wholeSheet?: boolean; ignoreHidden?: boolean; maxCells?: number } = {}) {
  const [data, setData] = useState<PreviewData | null>(null);
  const [version, setVersion] = useState(0);
  const refresh = useCallback(() => setVersion((v) => v + 1), []);
  useEffect(() => onContentChanged(refresh), [refresh]);

  const { wholeSheet = false, ignoreHidden = false, maxCells } = o;
  const first = useRef(true);
  useEffect(() => {
    let alive = true;
    const load = async () => {
      const range = wholeSheet ? await usedRangeOfActiveSheet() : target;
      return range ? loadPreview(range, ignoreHidden, maxCells) : null;
    };
    const timer = setTimeout(
      () =>
        void load()
          .catch(() => null)
          .then((d) => alive && setData(d)),
      first.current ? 0 : RELOAD_DELAY,
    );
    if (target || wholeSheet) first.current = false;
    return () => {
      alive = false;
      clearTimeout(timer);
    };
  }, [target, wholeSheet, ignoreHidden, maxCells, version]);

  return { data, refresh };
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
  overwritten: { backgroundColor: tokens.colorPaletteYellowBackground2 },
  note: { color: tokens.colorNeutralForeground3 },
  warning: { color: tokens.colorPaletteDarkOrangeForeground1 },
});

/** Gli spazi e gli a capo tolti o aggiunti non si vedrebbero: si mostrano con un segno. */
const visibleBlanks = (s: string) => s.replace(/[ \u00a0]/g, "·").replace(/\t/g, "→").replace(/\r?\n/g, "↵\n");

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

const cellTitle = (c: PreviewCell) => (c.state ? `${c.parts.map((p) => p.text).join("")}\n${t(`common.preview.${c.state}`)}` : c.parts.map((p) => p.text).join(""));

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
              <th key={i} className={mergeClasses(s.cell, s.head, !beforeAfter && s.oneLine, c.kind === "key" && s.key)} title={c.label}>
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
  /** Che cosa manca per poter eseguire: sostituisce l'anteprima. */
  problem?: string;
  /** Tabella a due colonne, prima e dopo, con una riga per cella. */
  beforeAfter?: boolean;
}

export function PreviewPanel({ data, table, code, summary, warning, problem, beforeAfter }: PreviewPanelProps) {
  const form = useStyles();
  const s = useTableStyles();
  if (!problem && !table && !code) return null;
  return (
    <div className={mergeClasses(form.section, s.panel)}>
      <Text weight="semibold">{t("common.preview")}</Text>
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
