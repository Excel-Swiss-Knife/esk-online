/** Riempi celle vuote e Svuota celle apparentemente vuote. */
import { useEffect, useMemo, useState } from "react";
import { Checkbox, Field, Radio, RadioGroup, Text } from "@fluentui/react-components";
import { buildEmptyCellsPreview, buildFillPreview, type EmptyCellsOptions, type FillOptions } from "@esk/core";
import { runEmptyCells, runFill } from "../excel/cellContents";
import { usedRangeOfActiveSheet } from "../excel/range";
import { t } from "../i18n";
import { recorded } from "../recording";
import { loadOptions, saveOptions } from "../store";
import { Description, RangeField, RunBar, useRunner, useStyles, useTargetRange, WholeSheet } from "./common";
import { PreviewPanel, usePreviewData } from "./Preview";

const FILL_DEFAULTS: FillOptions = { action: "fill", direction: "down", nullFormulas: false };

export function FillTool() {
  const s = useStyles();
  // Le celle vuote in fondo alla selezione vanno riempite anche se sono oltre l'area usata
  const range = useTargetRange({ clip: "fullLines" });
  const runner = useRunner();
  const [o, setO] = useState<FillOptions>(() => loadOptions("fill", FILL_DEFAULTS));
  useEffect(() => saveOptions("fill", o), [o]);
  const set = (patch: Partial<FillOptions>) => setO((prev) => ({ ...prev, ...patch }));

  const { data, refresh } = usePreviewData(range.target, { ignoreHidden: true });
  const preview = useMemo(() => (data ? buildFillPreview(data.grid, o, data.target) : null), [data, o]);

  const onRun = () =>
    runner.run(async () => {
      if (!range.target) return { kind: "error", text: t("common.noRange") };
      const { target } = range;
      const count = await recorded({ tool: "fill", options: o, target }, () => runFill(target, o));
      refresh();
      if (!count) return { kind: "info", text: t("common.nothingToDo") };
      return { kind: "success", text: `${t("common.cellsChanged", { count })} ${t("common.undoHint")}` };
    });

  return (
    <div className={s.form}>
      <Description text={t("fill.description")} />
      <RangeField label={t("common.range")} state={range} />
      <Field label={t("fill.action")}>
        <RadioGroup value={o.action} onChange={(_, d) => set({ action: d.value as FillOptions["action"] })}>
          <Radio value="fill" label={t("fill.action.fill")} />
          <Radio value="unfill" label={t("fill.action.unfill")} />
        </RadioGroup>
      </Field>
      <Field label={t("fill.direction")}>
        <RadioGroup value={o.direction} onChange={(_, d) => set({ direction: d.value as FillOptions["direction"] })}>
          <Radio value="down" label={t("fill.direction.down")} />
          <Radio value="right" label={t("fill.direction.right")} />
        </RadioGroup>
      </Field>
      {o.action === "fill" && <Checkbox label={t("fill.nullFormulas")} checked={o.nullFormulas} onChange={(_, d) => set({ nullFormulas: !!d.checked })} />}
      <PreviewPanel data={data} table={preview?.table} summary={[preview?.changed ? t("common.preview.changed", { count: preview.changed }) : t("common.nothingToDo")]} />
      <RunBar busy={runner.busy} disabled={!range.target} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}

const EMPTY_KINDS = ["ghost", "spaces", "nonPrintable", "nullFormulas"] as const;
const EMPTY_DEFAULTS: EmptyCellsOptions & { wholeSheet: boolean } = { wholeSheet: false, ghost: true, spaces: true, nonPrintable: true, nullFormulas: false };

export function EmptyCellsTool() {
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const [o, setO] = useState(() => loadOptions("emptyCells", EMPTY_DEFAULTS));
  useEffect(() => saveOptions("emptyCells", o), [o]);
  const something = EMPTY_KINDS.some((k) => o[k]);

  const { data, refresh } = usePreviewData(range.target, { wholeSheet: o.wholeSheet });
  const preview = useMemo(() => (data && something ? buildEmptyCellsPreview(data.grid, o, data.target, t("emptyCells.preview.ghost")) : null), [data, o]);

  const onRun = () =>
    runner.run(async () => {
      const target = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!target) return { kind: "error", text: t("common.noRange") };
      const { count, written } = await recorded({ tool: "emptyCells", options: o, target }, () => runEmptyCells(target, o));
      refresh();
      if (!written) return { kind: "info", text: t("common.nothingToDo") };
      return count ? { kind: "success", text: `${t("emptyCells.done", { count })} ${t("common.undoHint")}` } : { kind: "info", text: t("emptyCells.onlyGhost") };
    });

  return (
    <div className={s.form}>
      <Description text={t("emptyCells.description")} />
      <RangeField label={t("common.range")} state={range} disabled={o.wholeSheet} />
      <WholeSheet checked={o.wholeSheet} onChange={(wholeSheet) => setO({ ...o, wholeSheet })} />
      <div className={s.section}>
        <Text weight="semibold">{t("emptyCells.what")}</Text>
        {EMPTY_KINDS.map((k) => (
          <Checkbox key={k} label={t(`emptyCells.${k}`)} checked={o[k]} onChange={(_, d) => setO({ ...o, [k]: !!d.checked })} />
        ))}
        {o.nullFormulas && <Description text={t("emptyCells.nullFormulasHint")} />}
      </div>
      <PreviewPanel
        data={data}
        table={preview?.table}
        summary={[preview?.table.rows.length ? t("emptyCells.preview", { count: preview.table.rows.length + preview.table.more }) : t("common.nothingToDo")]}
        problem={something ? undefined : t("emptyCells.nothing")}
        beforeAfter
      />
      <RunBar busy={runner.busy} disabled={!something || (!o.wholeSheet && !range.target)} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
