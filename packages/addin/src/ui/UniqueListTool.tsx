import { useEffect, useMemo, useState } from "react";
import { Checkbox, Field, Radio, RadioGroup } from "@fluentui/react-components";
import { buildUniqueListPreview, uniqueList } from "@esk/core";
import { runUniqueList, type UniqueListRunOptions } from "../excel/cellContents";
import { cellFromAddress, usedRangeOfActiveSheet } from "../excel/range";
import { t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, IgnoreHidden, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { OutputField } from "./OutputField";
import { PreviewPanel, useDestination, usePreviewData } from "./Preview";

type Form = UniqueListRunOptions & { wholeSheet: boolean; newSheet: boolean };
const DEFAULTS: Form = { wholeSheet: false, newSheet: true, ignoreCase: true, ignoreHidden: false, types: "all", sort: "asc", overwrite: false };
const TYPES = ["all", "numbers", "text"] as const;
const SORTS = ["none", "asc", "desc"] as const;

export function UniqueListTool() {
  const s = useStyles();
  const range = useTargetRange({ pinned: true });
  const runner = useRunner();
  const [dest, setDest] = useState("");
  const [o, setO] = useState<Form>(() => loadOptions("uniqueList", DEFAULTS));
  // Il consenso a sovrascrivere vale solo per la destinazione corrente
  useEffect(() => saveOptions("uniqueList", { ...o, overwrite: false }), [o]);
  const set = (patch: Partial<Form>) => setO((prev) => ({ ...prev, ...patch }));
  const changeDest = (v: string) => {
    setDest(v);
    set({ overwrite: false });
  };

  const { data, refresh } = usePreviewData(range.target, { wholeSheet: o.wholeSheet, ignoreHidden: o.ignoreHidden });
  const preview = useMemo(() => {
    if (!data) return null;
    const items = uniqueList(data.grid, o);
    return { count: items.length, table: buildUniqueListPreview(data.grid, items, t("uniqueList.preview.column")) };
  }, [data, o.types, o.ignoreCase, o.sort]);
  const partial = data?.onlyRows !== undefined;
  const { notes } = useDestination(o.newSheet || partial ? null : dest, preview && { rows: preview.count, cols: 1 }, o.overwrite);
  const summary = !preview ? [] : !preview.count ? [t("uniqueList.none")] : partial ? [] : [t("uniqueList.preview", { count: preview.count }), ...notes];

  const onRun = () =>
    runner.run(async () => {
      const target = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!target) return { kind: "error", text: t("common.noRange") };
      const cell = o.newSheet ? null : await cellFromAddress(dest).catch(() => undefined);
      if (cell === undefined) return { kind: "error", text: t("copyVisible.badDest") };
      const done = await runUniqueList(target, cell, o);
      refresh();
      return { kind: "success", text: t("uniqueList.done", done) };
    });

  return (
    <div className={s.form}>
      <Description text={t("uniqueList.description")} />
      <RangeField label={t("common.range")} state={range} disabled={o.wholeSheet} />
      {!o.wholeSheet && <Description text={t("copyVisible.sourceHint")} />}
      <Checkbox label={t("common.wholeSheet")} checked={o.wholeSheet} onChange={(_, d) => set({ wholeSheet: !!d.checked })} />

      <div className={s.section}>
        <Field label={t("uniqueList.types")}>
          <RadioGroup value={o.types} onChange={(_, d) => set({ types: d.value as Form["types"] })}>
            {TYPES.map((x) => (
              <Radio key={x} value={x} label={t(`uniqueList.types.${x}`)} />
            ))}
          </RadioGroup>
        </Field>
        <Checkbox label={t("uniqueList.ignoreCase")} disabled={o.types === "numbers"} checked={o.ignoreCase} onChange={(_, d) => set({ ignoreCase: !!d.checked })} />
        <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => set({ ignoreHidden })} />
        <Field label={t("uniqueList.sort")}>
          <RadioGroup value={o.sort} onChange={(_, d) => set({ sort: d.value as Form["sort"] })}>
            {SORTS.map((x) => (
              <Radio key={x} value={x} label={t(`uniqueList.sort.${x}`)} />
            ))}
          </RadioGroup>
        </Field>
      </div>

      <OutputField label={t("uniqueList.output")} newSheet={o.newSheet} dest={dest} overwrite={o.overwrite} onChange={set} onDest={changeDest} />

      <PreviewPanel data={data} table={preview?.table} summary={summary} warning={notes.length > 0} />
      <RunBar busy={runner.busy} disabled={(!o.wholeSheet && !range.target) || (!o.newSheet && !dest.trim())} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
