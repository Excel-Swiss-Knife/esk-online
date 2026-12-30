/** Righe duplicate e Celle duplicate: stessa maschera, cambiano alcune opzioni. */
import { useEffect, useMemo, useState } from "react";
import { Checkbox, Field, Radio, RadioGroup, SpinButton } from "@fluentui/react-components";
import { buildDuplicateCellsPreview, buildDuplicateRowsPreview, type DuplicateAction, type DuplicateRowsReport } from "@esk/core";
import { REPORT_SHEET, runDuplicateCells } from "../excel/cellContents";
import { resized } from "../excel/range";
import { runDuplicates, type DuplicatesRunOptions } from "../excel/tools";
import { t } from "../i18n";
import { recorded } from "../recording";
import { loadOptions, saveOptions, type ToolId } from "../store";
import { ColumnList, useColumnList } from "./ColumnList";
import { Description, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { PreviewPanel, usePreviewData } from "./Preview";

interface DupFormState extends Omit<DuplicatesRunOptions, "columns" | "minDupes"> {
  useMinDupes: boolean;
  minDupes: number;
  report: boolean;
  ignoreEmpty: boolean;
  reportSheet: boolean;
}

const DEFAULTS: DupFormState = {
  hasHeader: true,
  action: "highlight",
  keepFirst: true,
  differentColors: false,
  color: "#FFFF00",
  useMinDupes: false,
  minDupes: 1,
  report: true,
  ignoreEmpty: true,
  reportSheet: false,
};

type What = "rows" | "cells";

function ReportView({ r, min, what }: { r: DuplicateRowsReport; min: number; what: What }) {
  const k = what === "cells" ? "dupCells" : "dup";
  if (r.rowsWithDupes === 0) return <>{t(`${k}.none`)}</>;
  const rows: Array<[string, number]> = [
    [t(`${k}.r.totalRows`), r.totalRows],
    [min > 0 ? t(`${k}.r.rowsWithMinDupes`, { min }) : t(`${k}.r.rowsWithDupes`), r.rowsWithDupes],
    [t(`${k}.r.totalDupeRows`), r.totalDupeRows],
    [t(`${k}.r.uniqueRows`), r.uniqueRows],
    [t("dup.r.maxDupes"), r.maxDupes],
  ];
  return (
    <div>
      <strong>{t("dup.reportTitle")}</strong>
      {rows.map(([label, v]) => (
        <div key={label}>
          {label}: <strong>{v}</strong>
        </div>
      ))}
    </div>
  );
}

export function DuplicatesTool({ id, what }: { id: ToolId; what: What }) {
  const cells = what === "cells";
  const k = cells ? "dupCells" : "dup";
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const [o, setO] = useState<DupFormState>(() => loadOptions(id, DEFAULTS));
  useEffect(() => saveOptions(id, o), [o]);
  const set = (patch: Partial<DupFormState>) => setO((prev) => ({ ...prev, ...patch }));

  const cols = useColumnList(cells ? null : range.target, o.hasHeader);

  // "Non fare nulla" mostra sempre il rapporto e mantiene la prima riga, come in VBA
  const isNothing = o.action === "nothing";
  const report = isNothing || o.report;
  const valid = !!range.target && (cells || cols.checked.length > 0);

  const min = o.useMinDupes ? Math.max(1, o.minDupes) : 0;
  const common = { ...o, keepFirst: isNothing || o.keepFirst, minDupes: min };

  const { data, refresh } = usePreviewData(range.target);
  const preview = useMemo(() => {
    if (!data) return null;
    if (cells) {
      if (o.action === "delete") return null;
      const labels = { value: t("dupCells.h.value"), count: t("dupCells.h.count"), empty: t("dupCells.empty") };
      return { empty: 0, ...buildDuplicateCellsPreview(data.grid, { ...common, action: o.action }, data.target, labels) };
    }
    return cols.checked.length ? buildDuplicateRowsPreview(data.grid, { ...common, columns: cols.checked }, data.target) : null;
  }, [data, o, cols.checked]);
  const groups = preview?.report.rowsWithDupes ?? 0;

  const onRun = () =>
    runner.run(async () => {
      if (!range.target) return { kind: "error", text: t("common.noRange") };
      if (!valid) return { kind: "error", text: t("dup.noColumns") };
      const { target } = range;
      const { action } = o;
      const r = await range.shrinking<DuplicateRowsReport & { deleted?: number }>(
        () =>
          recorded({ tool: id, options: o, target, keys: cols.checked }, () =>
            cells && action !== "delete" ? runDuplicateCells(target, { ...common, action }) : runDuplicates(target, { ...common, columns: cols.checked }),
          ),
        (before, x) => (x.deleted ? resized(before, { rows: before.rows - x.deleted }) : null),
      );
      refresh();
      const sheetNote = cells && o.reportSheet && r.rowsWithDupes > 0 && <div>{t("dupCells.sheetDone", { name: REPORT_SHEET })}</div>;
      if (!report) return { kind: "success", text: <>{`${t("common.done")} ${t("common.undoHint")}`}{sheetNote}</> };
      return { kind: r.rowsWithDupes ? "success" : "info", text: <><ReportView r={r} min={min} what={what} />{sheetNote}</> };
    });

  return (
    <div className={s.form}>
      <Description text={t(`${k}.description`)} />
      <RangeField label={t("dup.range")} state={range} />
      {cells ? (
        <Checkbox label={t("common.ignoreEmpty")} checked={o.ignoreEmpty} onChange={(_, d) => set({ ignoreEmpty: !!d.checked })} />
      ) : (
        <Checkbox label={t("dup.hasHeader")} checked={o.hasHeader} onChange={(_, d) => set({ hasHeader: !!d.checked })} />
      )}

      {!cells && <ColumnList label={t("dup.columns")} state={cols} />}

      <div className={s.section}>
        <Field label={t(`${k}.action`)}>
          <RadioGroup value={o.action} onChange={(_, d) => set({ action: d.value as DuplicateAction })}>
            <Radio value="highlight" label={t("dup.action.highlight")} />
            <Radio value="clear" label={t("dup.action.clear")} />
            {!cells && <Radio value="delete" label={t("dup.action.delete")} />}
            <Radio value="nothing" label={t("dup.action.nothing")} />
          </RadioGroup>
        </Field>
        <Checkbox
          label={o.action === "highlight" ? t(`${k}.includeFirst`) : t(`${k}.keepFirst`)}
          disabled={isNothing}
          checked={isNothing || o.keepFirst}
          onChange={(_, d) => set({ keepFirst: !!d.checked })}
        />
        {o.action === "highlight" && (
          <div className={s.row}>
            <Checkbox label={t("dup.diffColors")} checked={o.differentColors} onChange={(_, d) => set({ differentColors: !!d.checked })} />
            {!o.differentColors && (
              <Field label={t("dup.color")}>
                <input type="color" value={o.color} onChange={(e) => set({ color: e.target.value.toUpperCase() })} />
              </Field>
            )}
          </div>
        )}
        <div className={s.row}>
          <Checkbox label={t("dup.minDupes")} checked={o.useMinDupes} onChange={(_, d) => set({ useMinDupes: !!d.checked })} />
          <SpinButton
            aria-label={t("dup.minDupesValue")}
            disabled={!o.useMinDupes}
            min={1}
            max={999}
            value={o.minDupes}
            onChange={(_, d) => {
              const v = d.value ?? Number(d.displayValue);
              if (Number.isFinite(v)) set({ minDupes: Math.min(999, Math.max(1, Math.round(v as number))) });
            }}
            style={{ width: "80px" }}
          />
        </div>
        <Checkbox label={t("dup.report")} disabled={isNothing} checked={report} onChange={(_, d) => set({ report: !!d.checked })} />
        {cells && <Checkbox label={t("dupCells.reportSheet", { name: REPORT_SHEET })} checked={o.reportSheet} onChange={(_, d) => set({ reportSheet: !!d.checked })} />}
      </div>

      <PreviewPanel
        data={data}
        table={preview?.table}
        summary={[
          groups ? t(cells && o.action !== "delete" ? `dupCells.preview.${o.action}` : `dup.preview.${o.action}`, { count: preview!.affected, groups }) : t(`${k}.none`),
          ...(preview?.empty ? [t("dup.preview.empty", { count: preview.empty })] : []),
        ]}
        problem={!cells && cols.columns.length && !cols.checked.length ? t("dup.noColumns") : undefined}
      />

      <RunBar busy={runner.busy} disabled={!valid} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
