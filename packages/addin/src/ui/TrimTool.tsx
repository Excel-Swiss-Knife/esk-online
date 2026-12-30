import { useEffect, useMemo, useState } from "react";
import { Checkbox, Text } from "@fluentui/react-components";
import { buildCellsPreview, hasAnyTrimOption, trimChanges, type TrimOptions } from "@esk/core";
import { usedRangeOfActiveSheet } from "../excel/range";
import { runTrim } from "../excel/tools";
import { t } from "../i18n";
import { recorded } from "../recording";
import { loadOptions, saveOptions } from "../store";
import { Description, IgnoreHidden, RangeField, RunBar, useRunner, useStyles, useTargetRange, WholeSheet } from "./common";
import { CellsPreviewPanel, usePreviewData } from "./Preview";

interface TrimFormState extends Required<TrimOptions> {
  wholeSheet: boolean;
  ignoreHidden: boolean;
}

const DEFAULTS: TrimFormState = { mode: "all", leading: false, trailing: false, inside: false, keepFormulas: false, wholeSheet: false, ignoreHidden: false };

export function TrimTool() {
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const [o, setO] = useState<TrimFormState>(() => loadOptions("trim", DEFAULTS));
  useEffect(() => saveOptions("trim", o), [o]);
  const set = (patch: Partial<TrimFormState>) => setO((prev) => ({ ...prev, ...patch }));

  const valid = hasAnyTrimOption(o) && (o.wholeSheet || !!range.target);

  const { data, refresh } = usePreviewData(range.target, o);
  const problem = hasAnyTrimOption(o) ? undefined : t("trim.noOption");
  const preview = useMemo(() => (data && !problem ? buildCellsPreview(data.grid, trimChanges(data.grid, o), data.target) : null), [data, o]);

  const onRun = () =>
    runner.run(async () => {
      const target = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!target) return { kind: "error", text: t("common.noRange") };
      const n = await recorded({ tool: "trim", options: o, target }, () => runTrim(target, o));
      refresh();
      return n === 0
        ? { kind: "info", text: t("common.nothingToDo") }
        : { kind: "success", text: `${t("common.cellsChanged", { count: n })} ${t("common.undoHint")}` };
    });

  return (
    <div className={s.form}>
      <Description text={t("trim.description")} />
      <RangeField label={t("common.range")} state={range} disabled={o.wholeSheet} />
      <WholeSheet checked={o.wholeSheet} onChange={(wholeSheet) => set({ wholeSheet })} />

      <div className={s.section}>
        <Text weight="semibold">{t("trim.what")}</Text>
        <Checkbox label={t("trim.all")} checked={o.mode === "all"} onChange={(_, d) => set({ mode: d.checked ? "all" : "custom" })} />
        <Checkbox label={t("trim.leading")} disabled={o.mode === "all"} checked={o.leading} onChange={(_, d) => set({ leading: !!d.checked })} />
        <Checkbox label={t("trim.trailing")} disabled={o.mode === "all"} checked={o.trailing} onChange={(_, d) => set({ trailing: !!d.checked })} />
        <Checkbox label={t("trim.inside")} disabled={o.mode === "all"} checked={o.inside} onChange={(_, d) => set({ inside: !!d.checked })} />
        <Checkbox label={t("trim.keepFormulas")} disabled={o.mode !== "all"} checked={o.keepFormulas} onChange={(_, d) => set({ keepFormulas: !!d.checked })} />
        <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => set({ ignoreHidden })} />
      </div>

      <CellsPreviewPanel data={data} preview={preview} problem={problem} />

      <RunBar busy={runner.busy} disabled={!valid} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
