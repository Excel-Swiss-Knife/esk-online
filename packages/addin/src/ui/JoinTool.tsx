/** Concatena colonne e Concatena righe: stessa maschera, cambia solo l'asse. */
import { useEffect, useMemo, useState } from "react";
import { Button, Checkbox, Field, Input, Radio, RadioGroup } from "@fluentui/react-components";
import { SPECIAL_TOKENS, buildJoinPreview, joinTooLong, planJoin, type JoinAxis, type SpecialTokenKind } from "@esk/core";
import { resized } from "../excel/range";
import { runJoin, type JoinRunOptions } from "../excel/tools";
import { t } from "../i18n";
import { recorded } from "../recording";
import { loadOptions, saveOptions, type ToolId } from "../store";
import { Description, IgnoreHidden, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { PreviewPanel, useDestination, usePreviewData } from "./Preview";

const SPECIALS: SpecialTokenKind[] = ["space", "tab", "crlf"];
type Form = Omit<JoinRunOptions, "axis">;
const DEFAULTS: Form = {
  delimiter: "",
  ignoreEmpty: true,
  ignoreHidden: true,
  originals: "nothing",
  inPlace: true,
  destination: "",
  overwrite: false,
};

export function JoinTool({ id, axis }: { id: ToolId; axis: JoinAxis }) {
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const [o, setO] = useState<Form>(() => loadOptions(id, DEFAULTS));
  // La destinazione e il consenso a sovrascrivere valgono solo per l'esecuzione corrente
  useEffect(() => saveOptions(id, { ...o, destination: "", overwrite: false }), [o]);
  const set = (patch: Partial<Form>) => setO((prev) => ({ ...prev, ...patch }));

  const enough = !!range.target && (axis === "columns" ? range.target.cols : range.target.rows) > 1;

  const { data, refresh } = usePreviewData(range.target, { ignoreHidden: o.ignoreHidden });
  const preview = useMemo(() => {
    if (!data || (axis === "columns" ? data.target.cols : data.target.rows) < 2) return null;
    const plan = planJoin(data.grid, { ...o, axis });
    return { plan, tooLong: joinTooLong(plan), table: buildJoinPreview(data.grid, plan, { axis, inPlace: o.inPlace }, data.target, t("join.result")) };
  }, [data, o.delimiter, o.ignoreEmpty, o.originals, o.inPlace, axis]);
  const size = range.target && { rows: axis === "columns" ? range.target.rows : 1, cols: axis === "columns" ? 1 : range.target.cols };
  const dest = useDestination(o.inPlace ? null : o.destination, size, o.overwrite, range.target?.sheet);
  const summary: string[] = [];
  const notes: string[] = [];
  if (preview && data) {
    if (data.onlyRows === undefined || axis === "rows") summary.push(t(`join.preview.${axis}`, { count: preview.plan.results.length }));
    if (preview.tooLong) notes.push(t("join.tooLong"));
    const at = dest.cell && (axis === "columns" ? dest.cell.col - data.target.col : dest.cell.row - data.target.row);
    if (!o.inPlace && at !== null && preview.plan.remove.includes(at)) notes.push(t("join.destinationDeleted"));
    else notes.push(...dest.notes);
  }

  const onRun = () =>
    runner.run(async () => {
      if (!range.target || !enough) return { kind: "error", text: t(`join.min.${axis}`) };
      if (!o.inPlace && !o.destination.trim()) return { kind: "error", text: t("join.noDestination") };
      const { target } = range;
      const r = await range.shrinking(
        () => recorded({ tool: id, options: o, target }, () => runJoin(target, { ...o, axis }), (x) => x.ok),
        (before, x) => (x.ok ? resized(before, axis === "columns" ? { cols: before.cols - x.removed } : { rows: before.rows - x.removed }) : null),
      );
      refresh();
      if (!r.ok) return { kind: "error", text: t(`join.${r.reason}`) };
      return { kind: "success", text: `${t(`join.done.${axis}`, { count: r.count })} ${t("common.undoHint")}` };
    });

  return (
    <div className={s.form}>
      <Description text={t(`join.description.${axis}`)} />
      <RangeField label={t("join.range")} state={range} hint={range.target && !enough ? t(`join.min.${axis}`) : undefined} />

      <div className={s.section}>
        <Field label={t("join.delimiter")}>
          <Input value={o.delimiter} onChange={(_, d) => set({ delimiter: d.value })} />
        </Field>
        <div className={s.row}>
          {SPECIALS.map((k) => (
            <Button key={k} size="small" onClick={() => set({ delimiter: o.delimiter + SPECIAL_TOKENS[k] })}>
              + {t(`split.special.${k}`)}
            </Button>
          ))}
        </div>
      </div>

      <div className={s.section}>
        <Field label={t("join.destination")}>
          <RadioGroup value={o.inPlace ? "inPlace" : "cell"} onChange={(_, d) => set({ inPlace: d.value === "inPlace" })}>
            <Radio value="inPlace" label={t(`join.inPlace.${axis}`)} />
            <Radio value="cell" label={t("join.startAt")} />
          </RadioGroup>
        </Field>
        {!o.inPlace && (
          <>
            <Field label={t("join.destinationCell")}>
              <Input value={o.destination} placeholder="H1" onChange={(_, d) => set({ destination: d.value })} />
            </Field>
            <Checkbox label={t("join.overwrite")} checked={o.overwrite} onChange={(_, d) => set({ overwrite: !!d.checked })} />
          </>
        )}
        <Field label={t(`join.originals.${axis}`)}>
          <RadioGroup value={o.originals} onChange={(_, d) => set({ originals: d.value as Form["originals"] })}>
            <Radio value="clear" label={t("join.clear")} />
            <Radio value="delete" label={t(`join.delete.${axis}`)} />
            <Radio value="nothing" label={t("join.nothing")} />
          </RadioGroup>
        </Field>
        <Checkbox label={t("common.ignoreEmpty")} checked={o.ignoreEmpty} onChange={(_, d) => set({ ignoreEmpty: !!d.checked })} />
        <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => set({ ignoreHidden })} />
      </div>

      <PreviewPanel data={data} table={preview?.table} summary={[...summary, ...notes]} warning={notes.length > 0} />
      <RunBar busy={runner.busy} disabled={!enough} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
