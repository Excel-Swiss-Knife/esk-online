import { useEffect, useMemo, useState } from "react";
import { Button, Checkbox, Field, Input } from "@fluentui/react-components";
import { buildCopyPreview, visibleIndexes } from "@esk/core";
import { copyVisible, findCopyTarget, type CopyVisibleOptions } from "../excel/copyVisible";
import { cellFromAddress, selectedCellAddress } from "../excel/range";
import { t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { PreviewPanel, useLive, usePreviewData } from "./Preview";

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

  const { data, refresh } = usePreviewData(range.target, { ignoreHidden: true });
  const lines = useMemo(() => {
    if (!data) return null;
    // hidden = riga nascosta oppure colonna nascosta
    const { hidden, values } = data.grid;
    const all = values[0].map((_, c) => c);
    const rows = visibleIndexes(values.length, (r) => all.every((c) => !!hidden?.(r, c)));
    return { rows, cols: rows.length ? visibleIndexes(all.length, (c) => !!hidden?.(rows[0], c)) : [] };
  }, [data]);
  const place = useLive(async () => {
    if (!data || !lines?.rows.length || !dest.trim()) return null;
    // Un indirizzo ancora incompleto non è un errore da segnalare
    const cell = await cellFromAddress(dest).catch(() => null);
    return cell && findCopyTarget(data.target, cell, lines.rows, lines.cols);
  }, [data, lines, dest]);
  const preview = useMemo(() => {
    if (!data || !lines?.rows.length) return null;
    // Subito dopo un cambio di intervallo la destinazione trovata riguarda ancora quello precedente
    const target = place.value?.rows.length === lines.rows.length && place.value.cols.length === lines.cols.length ? place.value : undefined;
    return buildCopyPreview(data.grid, lines.rows, lines.cols, data.target, target);
  }, [data, lines, place.value]);
  const partial = data?.onlyRows !== undefined;
  const summary = preview && lines && !partial ? [t("copyVisible.preview", { rows: lines.rows.length, cols: lines.cols.length })] : [];
  if (preview?.occupied && !o.overwrite) summary.push(t("copyVisible.occupied"));
  else if (preview?.occupied && !partial) summary.push(t("common.preview.willOverwrite", { count: preview.occupied }));

  const onRun = () =>
    runner.run(async () => {
      if (!range.target) return { kind: "error", text: t("common.noRange") };
      if (!dest.trim()) return { kind: "error", text: t("copyVisible.noDest") };
      const cell = await cellFromAddress(dest).catch(() => null);
      if (!cell) return { kind: "error", text: t("copyVisible.badDest") };
      const count = await copyVisible(range.target, cell, o);
      refresh();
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
      <PreviewPanel
        data={data}
        table={preview?.table}
        summary={summary}
        warning={!!preview?.occupied}
        problem={lines && !lines.rows.length && !partial ? t("copyVisible.nothingVisible") : place.problem}
      />
      <RunBar busy={runner.busy} disabled={!range.target || !dest.trim()} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
