import { useEffect, useState } from "react";
import { Button, Checkbox, Field, Input } from "@fluentui/react-components";
import { copyVisible, type CopyVisibleOptions } from "../excel/copyVisible";
import { cellFromAddress, selectedCellAddress } from "../excel/range";
import { t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";

const DEFAULTS: CopyVisibleOptions = { keepFormats: true, overwrite: false };

export function CopyVisibleTool() {
  const s = useStyles();
  const range = useTargetRange({ pinned: true });
  const runner = useRunner();
  const [dest, setDest] = useState("");
  const [o, setO] = useState<CopyVisibleOptions>(() => loadOptions("copyVisible", DEFAULTS));
  // Il consenso a sovrascrivere vale solo per la destinazione corrente
  useEffect(() => saveOptions("copyVisible", { ...o, overwrite: false }), [o]);
  const set = (patch: Partial<CopyVisibleOptions>) => setO((prev) => ({ ...prev, ...patch }));
  const changeDest = (v: string) => {
    setDest(v);
    set({ overwrite: false });
  };

  const onRun = () =>
    runner.run(async () => {
      if (!range.target) return { kind: "error", text: t("common.noRange") };
      if (!dest.trim()) return { kind: "error", text: t("copyVisible.noDest") };
      const cell = await cellFromAddress(dest).catch(() => null);
      if (!cell) return { kind: "error", text: t("copyVisible.badDest") };
      const count = await copyVisible(range.target, cell, o);
      return { kind: "success", text: `${t("copyVisible.done", { count })} ${t("common.undoHint")}` };
    });

  return (
    <div className={s.form}>
      <Description text={t("copyVisible.description")} />
      <RangeField label={t("copyVisible.source")} state={range} />
      <Description text={t("copyVisible.sourceHint")} />
      <div className={s.row}>
        <Field label={t("copyVisible.dest")} className={s.grow}>
          <Input value={dest} placeholder="Foglio2!A1" onChange={(_, d) => changeDest(d.value)} />
        </Field>
        <Button onClick={() => void selectedCellAddress().then(changeDest, () => undefined)}>{t("common.useSelection")}</Button>
      </div>
      <Description text={t("copyVisible.destHint")} />
      <div className={s.section}>
        <Checkbox label={t("copyVisible.keepFormats")} checked={o.keepFormats} onChange={(_, d) => set({ keepFormats: !!d.checked })} />
        <Checkbox label={t("copyVisible.overwrite")} checked={o.overwrite} onChange={(_, d) => set({ overwrite: !!d.checked })} />
      </div>
      <RunBar busy={runner.busy} disabled={!range.target || !dest.trim()} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
