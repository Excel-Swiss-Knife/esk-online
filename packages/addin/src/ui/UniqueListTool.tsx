import { useEffect, useState } from "react";
import { Button, Checkbox, Field, Input, Radio, RadioGroup } from "@fluentui/react-components";
import { runUniqueList, type UniqueListRunOptions } from "../excel/cellContents";
import { cellFromAddress, selectedCellAddress, usedRangeOfActiveSheet } from "../excel/range";
import { t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, IgnoreHidden, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";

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

  const onRun = () =>
    runner.run(async () => {
      const target = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!target) return { kind: "error", text: t("common.noRange") };
      const cell = o.newSheet ? null : await cellFromAddress(dest).catch(() => undefined);
      if (cell === undefined) return { kind: "error", text: t("copyVisible.badDest") };
      return { kind: "success", text: t("uniqueList.done", await runUniqueList(target, cell, o)) };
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

      <div className={s.section}>
        <Field label={t("uniqueList.output")}>
          <RadioGroup value={o.newSheet ? "sheet" : "cell"} onChange={(_, d) => set({ newSheet: d.value === "sheet" })}>
            <Radio value="sheet" label={t("uniqueList.output.sheet")} />
            <Radio value="cell" label={t("uniqueList.output.cell")} />
          </RadioGroup>
        </Field>
        {!o.newSheet && (
          <>
            <div className={s.row}>
              <Field label={t("copyVisible.dest")} className={s.grow}>
                <Input value={dest} placeholder="Foglio2!A1" onChange={(_, d) => changeDest(d.value)} />
              </Field>
              <Button onClick={() => void selectedCellAddress().then(changeDest, () => undefined)}>{t("common.useSelection")}</Button>
            </div>
            <Description text={t("copyVisible.destHint")} />
            <Checkbox label={t("copyVisible.overwrite")} checked={o.overwrite} onChange={(_, d) => set({ overwrite: !!d.checked })} />
          </>
        )}
      </div>

      <RunBar busy={runner.busy} disabled={(!o.wholeSheet && !range.target) || (!o.newSheet && !dest.trim())} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
