/** Inserisci righe e Inserisci colonne: stessa maschera, cambia l'asse. Il numero preso da una colonna e il riempimento valgono solo per le righe, come in VBA. */
import { useEffect, useMemo, useState } from "react";
import { Button, Checkbox, Field, Radio, RadioGroup, Select } from "@fluentui/react-components";
import { buildInsertPreview, planInsertions, subtotalLines, totalInserted, transposeGrid, type InsertOptions } from "@esk/core";
import { listRows, runInsert, subtotalLabel, type Axis } from "../excel/lines";
import { listColumns } from "../excel/tools";
import { resized, usedRangeOfActiveSheet, type TargetRange } from "../excel/range";
import { t } from "../i18n";
import { loadOptions, saveOptions, type ToolId } from "../store";
import { Description, NumberField, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { PreviewPanel, usePreviewData } from "./Preview";

type Form = InsertOptions & { wholeSheet: boolean };
const DEFAULTS: Form = { wholeSheet: false, header: 1, where: "every", step: 1, key: 0, count: 1, minusOne: false, extra: "none" };

export function InsertTool({ id, axis }: { id: ToolId; axis: Axis }) {
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const [o, setO] = useState<Form>(() => loadOptions(id, DEFAULTS));
  // La colonna scelta dipende dai dati: non si ricorda
  useEffect(() => saveOptions(id, { ...o, key: 0 }), [o]);
  const set = (patch: Partial<Form>) => setO((prev) => ({ ...prev, ...patch }));
  const byRows = axis === "rows";

  const [whole, setWhole] = useState<TargetRange | null>(null);
  useEffect(() => {
    if (o.wholeSheet) void usedRangeOfActiveSheet().then(setWhole, () => setWhole(null));
  }, [o.wholeSheet, range.target]);
  const target = o.wholeSheet ? whole : range.target;

  const [keys, setKeys] = useState<string[]>([]);
  const hasHeader = o.header > 0;
  useEffect(() => {
    if (!target) return setKeys([]);
    let alive = true;
    (byRows ? listColumns(target, hasHeader) : listRows(target))
      .then((names) => alive && setKeys(names))
      .catch(() => alive && setKeys([]));
    return () => {
      alive = false;
    };
  }, [target, hasHeader]);
  const key = o.key < keys.length ? o.key : 0;

  const byCount = o.where === "count";
  // I subtotali riguardano un blocco: non hanno senso quando si inserisce dopo ogni riga
  const extra = byCount && o.extra === "subtotal" ? "none" : o.extra;

  const { data, refresh } = usePreviewData(range.target, { wholeSheet: o.wholeSheet, ignoreHidden: true });
  const preview = useMemo(() => {
    if (!data) return null;
    const grid = byRows ? data.grid : transposeGrid(data.grid);
    if (o.where !== "every" && key >= grid.values[0].length) return null;
    const options = { ...o, key, extra };
    // Se i dati continuano oltre le righe lette non si sa dove finisce l'ultimo blocco
    const cut = byRows && data.onlyRows !== undefined;
    const plan = planInsertions(grid.values, options).filter((x) => !cut || x.after < grid.values.length - 1);
    const sums = extra === "subtotal" ? subtotalLines(grid, options) : [];
    return { count: totalInserted(plan), cut, table: buildInsertPreview(grid, plan, sums, { extra }, axis, data.target, (x) => subtotalLabel(grid, options, x)) };
  }, [data, o, key, extra, axis]);

  const onRun = () =>
    runner.run(async () => {
      const current = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!current) return { kind: "error", text: t("common.noRange") };
      const count = await range.resizing(
        () => runInsert(current, axis, { ...o, key, extra }),
        (before, n) => (o.wholeSheet ? null : resized(before, byRows ? { rows: before.rows + n } : { cols: before.cols + n })),
      );
      refresh();
      if (!count) return { kind: "info", text: t("insert.none") };
      return { kind: "success", text: `${t(`insert.done.${axis}`, { count })} ${t("common.undoHint")}` };
    });

  return (
    <div className={s.form}>
      <Description text={t(`insert.description.${axis}`)} />
      <RangeField label={t("insert.range")} state={range} disabled={o.wholeSheet} />
      <Checkbox label={t("common.wholeSheet")} checked={o.wholeSheet} onChange={(_, d) => set({ wholeSheet: !!d.checked })} />
      <NumberField label={t(`insert.header.${axis}`)} min={0} max={99} value={o.header} onChange={(header) => set({ header })} />

      <div className={s.section}>
        <Field label={t(`insert.where.${axis}`)}>
          <RadioGroup value={o.where} onChange={(_, d) => set({ where: d.value as Form["where"] })}>
            <Radio value="every" label={t(`insert.every.${axis}`)} />
            <Radio value="change" label={t(`insert.change.${axis}`)} />
            {byRows && <Radio value="count" label={t("insert.byCount")} />}
          </RadioGroup>
        </Field>
        {o.where === "every" ? (
          <NumberField label={t(`insert.step.${axis}`)} min={1} max={99999} value={o.step} onChange={(step) => set({ step })} />
        ) : (
          <Field label={t(`insert.key.${axis}`)}>
            <Select value={String(key)} onChange={(_, d) => set({ key: Number(d.value) })}>
              {keys.map((name, i) => (
                <option key={i} value={i}>
                  {name}
                </option>
              ))}
            </Select>
          </Field>
        )}
        {byCount ? (
          <Checkbox label={t("insert.minusOne")} checked={o.minusOne} onChange={(_, d) => set({ minusOne: !!d.checked })} />
        ) : (
          <NumberField label={t(`insert.count.${axis}`)} min={1} max={999} value={o.count} onChange={(count) => set({ count })} />
        )}
      </div>

      <div className={s.section}>
        <Field label={t(`insert.extra.${axis}`)}>
          <RadioGroup value={extra} onChange={(_, d) => set({ extra: d.value as Form["extra"] })}>
            <Radio value="none" label={t("insert.extra.none")} />
            <Radio value="subtotal" disabled={byCount} label={t(`insert.extra.subtotal.${axis}`)} />
            {byRows && <Radio value="fill" label={t("insert.extra.fill")} />}
          </RadioGroup>
        </Field>
        {extra === "subtotal" && <Description text={t(`insert.subtotalHint.${axis}`)} />}
      </div>

      <PreviewPanel
        data={data}
        table={preview?.table}
        summary={!preview ? [] : !preview.count ? [t("insert.none")] : preview.cut ? [] : [t(`insert.preview.${axis}`, { count: preview.count })]}
      />
      <RunBar busy={runner.busy} disabled={!target || (o.where !== "every" && !keys.length)} onRun={onRun} outcome={runner.outcome} />
      <div>
        <Button size="small" appearance="subtle" onClick={() => setO(DEFAULTS)}>
          {t("common.defaults")}
        </Button>
      </div>
    </div>
  );
}
