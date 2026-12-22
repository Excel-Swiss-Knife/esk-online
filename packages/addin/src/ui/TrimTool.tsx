import { useEffect, useState } from "react";
import { Checkbox, Text } from "@fluentui/react-components";
import { hasAnyTrimOption, type TrimOptions } from "@esk/core";
import { usedRangeOfActiveSheet } from "../excel/range";
import { runTrim } from "../excel/tools";
import { t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, IgnoreHidden, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";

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

  const onRun = () =>
    runner.run(async () => {
      const target = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!target) return { kind: "error", text: t("common.noRange") };
      const n = await runTrim(target, o);
      return n === 0
        ? { kind: "info", text: t("common.nothingToDo") }
        : { kind: "success", text: `${t("common.cellsChanged", { count: n })} ${t("common.undoHint")}` };
    });

  return (
    <div className={s.form}>
      <Description text={t("trim.description")} />
      <RangeField label={t("common.range")} state={range} disabled={o.wholeSheet} />
      <Checkbox label={t("common.wholeSheet")} checked={o.wholeSheet} onChange={(_, d) => set({ wholeSheet: !!d.checked })} />

      <div className={s.section}>
        <Text weight="semibold">{t("trim.what")}</Text>
        <Checkbox label={t("trim.all")} checked={o.mode === "all"} onChange={(_, d) => set({ mode: d.checked ? "all" : "custom" })} />
        <Checkbox label={t("trim.leading")} disabled={o.mode === "all"} checked={o.leading} onChange={(_, d) => set({ leading: !!d.checked })} />
        <Checkbox label={t("trim.trailing")} disabled={o.mode === "all"} checked={o.trailing} onChange={(_, d) => set({ trailing: !!d.checked })} />
        <Checkbox label={t("trim.inside")} disabled={o.mode === "all"} checked={o.inside} onChange={(_, d) => set({ inside: !!d.checked })} />
        <Checkbox label={t("trim.keepFormulas")} disabled={o.mode !== "all"} checked={o.keepFormulas} onChange={(_, d) => set({ keepFormulas: !!d.checked })} />
        <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => set({ ignoreHidden })} />
        {!hasAnyTrimOption(o) && <Text size={200}>{t("trim.noOption")}</Text>}
      </div>

      <RunBar busy={runner.busy} disabled={!valid} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
