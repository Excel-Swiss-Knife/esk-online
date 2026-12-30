/** Elimina righe/colonne vuote o nascoste ed Elimina righe parzialmente vuote. */
import { useEffect, useMemo, useState } from "react";
import { Button, Checkbox, Text } from "@fluentui/react-components";
import { buildDeletionPreview, partiallyEmptyRows, planLineDeletions, rectAfterDeletion } from "@esk/core";
import { runDeleteLines, runDeletePartial, type DeleteLinesOptions } from "../excel/lines";
import { resized, usedRangeOfActiveSheet } from "../excel/range";
import { t } from "../i18n";
import { recorded } from "../recording";
import { loadOptions, saveOptions } from "../store";
import { ColumnList, useColumnList } from "./ColumnList";
import { Description, NumberField, RangeField, RunBar, useRunner, useStyles, useTargetRange, WholeSheet } from "./common";
import { PreviewPanel, usePreviewData } from "./Preview";

interface LinesForm extends DeleteLinesOptions {
  wholeSheet: boolean;
  useFirstRows: boolean;
  useFirstCols: boolean;
}

const LINES_DEFAULTS: LinesForm = {
  wholeSheet: false,
  emptyRows: true,
  emptyCols: false,
  nullFormulas: false,
  hiddenRows: false,
  hiddenCols: false,
  valuesFirst: false,
  useFirstRows: false,
  firstRows: 1,
  useFirstCols: false,
  firstCols: 1,
};

export function DeleteLinesTool() {
  const s = useStyles();
  // Le righe vuote prima dei dati contano; da una cella sola non si parte dall'area attorno, che non ha mai righe vuote
  const range = useTargetRange({ expandSingleCell: "sheet", clip: "fromTop" });
  const runner = useRunner();
  const [o, setO] = useState<LinesForm>(() => loadOptions("deleteLines", LINES_DEFAULTS));
  useEffect(() => saveOptions("deleteLines", o), [o]);
  const set = (patch: Partial<LinesForm>) => setO((prev) => ({ ...prev, ...patch }));
  const check = (key: keyof LinesForm, disabled = false) => (
    <Checkbox label={t(`deleteLines.${key as "emptyRows"}`)} disabled={disabled} checked={!disabled && !!o[key]} onChange={(_, d) => set({ [key]: !!d.checked })} />
  );

  const empties = o.emptyRows || o.emptyCols;
  const hidden = o.hiddenRows || o.hiddenCols;
  const something = empties || hidden || o.useFirstRows || o.useFirstCols;

  // Una riga è vuota solo se lo è in tutto il foglio: si legge da A1, non solo l'intervallo
  const { data, refresh } = usePreviewData(range.target, { wholeSheet: o.wholeSheet, fromTop: true, ignoreHidden: hidden });
  const partial = data?.onlyRows !== undefined;
  const preview = useMemo(() => {
    const span = o.wholeSheet ? data?.target : range.target;
    if (!data || !span || !something) return null;
    // Con le sole prime righe non si può dire che una colonna è vuota
    const plan = planLineDeletions(data.grid, span, { ...o, emptyCols: o.emptyCols && !partial, firstRows: o.useFirstRows ? o.firstRows : 0, firstCols: o.useFirstCols ? o.firstCols : 0 });
    return plan ? { ...plan, table: buildDeletionPreview(data.grid, plan.rows, plan.cols, { row: 0, col: 0 }) } : null;
  }, [data, o, range.target]);
  const summary = preview
    ? [
        preview.rows.length || preview.cols.length ? t("deleteLines.preview", { rows: preview.rows.length, cols: preview.cols.length }) : t("deleteLines.none"),
        ...(partial && o.emptyCols ? [t("deleteLines.preview.colsUnknown")] : []),
      ]
    : [];

  const onRun = () =>
    runner.run(async () => {
      const target = o.wholeSheet ? await usedRangeOfActiveSheet("fromTop") : range.target;
      if (!target) return { kind: "error", text: t("common.noRange") };
      const r = await range.shrinking(
        () =>
          recorded(
            { tool: "deleteLines", options: o, target },
            () => runDeleteLines(target, { ...o, firstRows: o.useFirstRows ? o.firstRows : 0, firstCols: o.useFirstCols ? o.firstCols : 0 }),
            (x) => x.lines,
          ),
        (before, x) => (before.sheet === target.sheet ? resized(before, rectAfterDeletion(before, x.lines)) : null),
      );
      refresh();
      if (!r.rows && !r.cols) return { kind: "info", text: t("deleteLines.none") };
      const parts = [t("deleteLines.done", { rows: r.rows, cols: r.cols }), r.filterRemoved ? t("deleteLines.filterRemoved") : "", t("common.undoHint")];
      return { kind: "success", text: parts.filter(Boolean).join(" ") };
    });

  return (
    <div className={s.form}>
      <Description text={t("deleteLines.description")} />
      <RangeField label={t("common.range")} state={range} disabled={o.wholeSheet} />
      <WholeSheet checked={o.wholeSheet} onChange={(wholeSheet) => set({ wholeSheet })} />

      <div className={s.section}>
        <Text weight="semibold">{t("deleteLines.empty")}</Text>
        {check("emptyRows")}
        {check("emptyCols")}
        {check("nullFormulas", !empties)}
      </div>
      <div className={s.section}>
        <Text weight="semibold">{t("deleteLines.hidden")}</Text>
        {check("hiddenRows")}
        {check("hiddenCols")}
        {check("valuesFirst", !hidden)}
      </div>
      <div className={s.section}>
        <Text weight="semibold">{t("deleteLines.firstTitle")}</Text>
        <Checkbox label={t("deleteLines.firstRows")} checked={o.useFirstRows} onChange={(_, d) => set({ useFirstRows: !!d.checked })} />
        {o.useFirstRows && <NumberField label={t("deleteLines.firstRowsN")} min={1} max={9999} value={o.firstRows} onChange={(firstRows) => set({ firstRows })} />}
        <Checkbox label={t("deleteLines.firstCols")} checked={o.useFirstCols} onChange={(_, d) => set({ useFirstCols: !!d.checked })} />
        {o.useFirstCols && <NumberField label={t("deleteLines.firstColsN")} min={1} max={999} value={o.firstCols} onChange={(firstCols) => set({ firstCols })} />}
      </div>

      <PreviewPanel data={data} table={preview?.table} summary={summary} problem={something ? undefined : t("deleteLines.nothing")} />
      <RunBar busy={runner.busy} disabled={!something || (!o.wholeSheet && !range.target)} onRun={onRun} outcome={runner.outcome} />
      <div>
        <Button size="small" appearance="subtle" onClick={() => setO(LINES_DEFAULTS)}>
          {t("common.defaults")}
        </Button>
      </div>
    </div>
  );
}

const PARTIAL_DEFAULTS = { hasHeader: true, advanced: false };

export function DeletePartialTool() {
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const [o, setO] = useState(() => loadOptions("deletePartial", PARTIAL_DEFAULTS));
  useEffect(() => saveOptions("deletePartial", o), [o]);
  const cols = useColumnList(range.target, o.hasHeader, false);

  const { data, refresh } = usePreviewData(range.target);
  const preview = useMemo(() => {
    if (!data || !cols.checked.length) return null;
    const rows = partiallyEmptyRows(data.grid, { ...o, columns: cols.checked });
    return { rows, table: buildDeletionPreview(data.grid, rows, [], data.target) };
  }, [data, o, cols.checked]);

  const onRun = () =>
    runner.run(async () => {
      if (!range.target) return { kind: "error", text: t("common.noRange") };
      const { target } = range;
      const count = await range.shrinking(
        () => recorded({ tool: "deletePartial", options: o, target, keys: cols.checked }, () => runDeletePartial(target, { ...o, columns: cols.checked })),
        (before, deleted) => resized(before, { rows: before.rows - deleted }),
      );
      refresh();
      if (!count) return { kind: "info", text: t("deleteLines.none") };
      return { kind: "success", text: `${t("deletePartial.done", { count })} ${t("common.undoHint")}` };
    });

  return (
    <div className={s.form}>
      <Description text={t("deletePartial.description")} />
      <RangeField label={t("deletePartial.range")} state={range} />
      <Checkbox label={t("dup.hasHeader")} checked={o.hasHeader} onChange={(_, d) => setO({ ...o, hasHeader: !!d.checked })} />
      <ColumnList label={t("deletePartial.columns")} state={cols} />
      <div className={s.section}>
        <Checkbox label={t("deletePartial.advanced")} checked={o.advanced} onChange={(_, d) => setO({ ...o, advanced: !!d.checked })} />
        <Description text={t("deletePartial.advancedHint")} />
      </div>
      <PreviewPanel
        data={data}
        table={preview?.table}
        summary={[preview?.rows.length ? t("deletePartial.preview", { count: preview.rows.length }) : t("deleteLines.none")]}
        problem={cols.columns.length && !cols.checked.length ? t("dup.noColumns") : undefined}
      />
      <RunBar busy={runner.busy} disabled={!range.target || !cols.checked.length} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
