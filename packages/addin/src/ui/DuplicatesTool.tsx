import { useEffect, useState } from "react";
import { Checkbox, Field, Input, Radio, RadioGroup, SpinButton, Text } from "@fluentui/react-components";
import type { DuplicateAction, DuplicateRowsReport } from "@esk/core";
import { listColumns, runDuplicates, type DuplicatesRunOptions } from "../excel/tools";
import { t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";

interface DupFormState extends Omit<DuplicatesRunOptions, "columns" | "minDupes"> {
  useMinDupes: boolean;
  minDupes: number;
  report: boolean;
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
};

function ReportView({ r, min }: { r: DuplicateRowsReport; min: number }) {
  if (r.rowsWithDupes === 0) return <>{t("dup.none")}</>;
  const rows: Array<[string, number]> = [
    [t("dup.r.totalRows"), r.totalRows],
    [min > 0 ? t("dup.r.rowsWithMinDupes", { min }) : t("dup.r.rowsWithDupes"), r.rowsWithDupes],
    [t("dup.r.totalDupeRows"), r.totalDupeRows],
    [t("dup.r.uniqueRows"), r.uniqueRows],
    [t("dup.r.maxDupes"), r.maxDupes],
  ];
  return (
    <div>
      <strong>{t("dup.reportTitle")}</strong>
      {rows.map(([k, v]) => (
        <div key={k}>
          {k}: <strong>{v}</strong>
        </div>
      ))}
    </div>
  );
}

export function DuplicatesTool() {
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const [o, setO] = useState<DupFormState>(() => loadOptions("duplicates", DEFAULTS));
  useEffect(() => saveOptions("duplicates", o), [o]);
  const set = (patch: Partial<DupFormState>) => setO((prev) => ({ ...prev, ...patch }));

  const [columns, setColumns] = useState<string[]>([]);
  const [checked, setChecked] = useState<number[]>([]);
  const [filter, setFilter] = useState("");

  // Elenco colonne: si ricarica quando cambia l'intervallo o l'opzione intestazioni
  useEffect(() => {
    if (!range.target) {
      setColumns([]);
      return;
    }
    let alive = true;
    listColumns(range.target, o.hasHeader)
      .then((names) => {
        if (!alive) return;
        setColumns(names);
        setChecked(names.map((_, i) => i));
      })
      .catch(() => alive && setColumns([]));
    return () => {
      alive = false;
    };
  }, [range.target, o.hasHeader]);

  // "Non fare nulla" mostra sempre il rapporto e mantiene la prima riga, come in VBA
  const isNothing = o.action === "nothing";
  const report = isNothing || o.report;
  const visible = columns.map((name, i) => ({ name, i })).filter((c) => c.name.toLowerCase().includes(filter.toLowerCase()));
  const valid = !!range.target && checked.length > 0;

  const onRun = () =>
    runner.run(async () => {
      if (!range.target) return { kind: "error", text: t("common.noRange") };
      if (!checked.length) return { kind: "error", text: t("dup.noColumns") };
      const min = o.useMinDupes ? Math.max(1, o.minDupes) : 0;
      const r = await runDuplicates(range.target, {
        ...o,
        keepFirst: isNothing || o.keepFirst,
        columns: [...checked].sort((a, b) => a - b),
        minDupes: min,
      });
      if (!report) return { kind: "success", text: `${t("common.done")} ${t("common.undoHint")}` };
      return { kind: r.rowsWithDupes ? "success" : "info", text: <ReportView r={r} min={min} /> };
    });

  return (
    <div className={s.form}>
      <Description text={t("dup.description")} />
      <RangeField label={t("dup.range")} state={range} />
      <Checkbox label={t("dup.hasHeader")} checked={o.hasHeader} onChange={(_, d) => set({ hasHeader: !!d.checked })} />

      <div className={s.section}>
        <Text weight="semibold">{t("dup.columns")}</Text>
        {columns.length > 8 && <Input placeholder={t("dup.filter")} value={filter} onChange={(_, d) => setFilter(d.value)} />}
        <Checkbox
          label={t("dup.allNone")}
          checked={checked.length === columns.length && columns.length > 0 ? true : checked.length ? "mixed" : false}
          onChange={(_, d) => setChecked(d.checked ? columns.map((_, i) => i) : [])}
        />
        <div className={s.list}>
          {visible.map(({ name, i }) => (
            <Checkbox
              key={i}
              label={name}
              checked={checked.includes(i)}
              onChange={(_, d) => setChecked((prev) => (d.checked ? [...prev, i] : prev.filter((x) => x !== i)))}
            />
          ))}
        </div>
      </div>

      <div className={s.section}>
        <Field label={t("dup.action")}>
          <RadioGroup value={o.action} onChange={(_, d) => set({ action: d.value as DuplicateAction })}>
            <Radio value="highlight" label={t("dup.action.highlight")} />
            <Radio value="clear" label={t("dup.action.clear")} />
            <Radio value="delete" label={t("dup.action.delete")} />
            <Radio value="nothing" label={t("dup.action.nothing")} />
          </RadioGroup>
        </Field>
        <Checkbox
          label={o.action === "highlight" ? t("dup.includeFirst") : t("dup.keepFirst")}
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
      </div>

      <RunBar busy={runner.busy} disabled={!valid} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
