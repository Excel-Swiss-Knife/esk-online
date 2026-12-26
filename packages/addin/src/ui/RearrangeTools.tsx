/** Maschere di Compatta, Specchia, Ordina in modo casuale e Mescola. */
import { useEffect, useState, type ReactNode } from "react";
import { Button, Checkbox, Field, Input, Radio, RadioGroup, Text } from "@fluentui/react-components";
import { compactOrder, mirrorOrder, randomLinesOrder, shuffleOrder, type Grid, type LineAxis, type PushDirection } from "@esk/core";
import { canSkipHidden } from "../excel/grid";
import { cellFromAddress, selectedCellAddress, usedRangeOfActiveSheet, type TargetRange } from "../excel/range";
import { runRearrange, type CopyDestination, type RearrangeRunOptions } from "../excel/rearrange";
import { t } from "../i18n";
import { loadOptions, saveOptions, type ToolId } from "../store";
import { Description, NumberField, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";

type Common = RearrangeRunOptions & { wholeSheet: boolean };

interface Props<O extends object> {
  id: ToolId;
  description: string;
  defaults: O & RearrangeRunOptions;
  /** Parte dell'intervallo da elaborare, ad esempio senza intestazioni. */
  area?: (target: TargetRange, o: O) => TargetRange;
  order: (grid: Grid, o: O) => number[];
  problem?: (target: TargetRange, o: O) => string | undefined;
  /** Destinazione, se il risultato va altrove. */
  destination?: (o: O) => Promise<CopyDestination | undefined>;
  copies?: (o: O) => boolean;
  /** L'intervallo non segue la selezione, che serve per scegliere la destinazione. */
  pinned?: boolean;
  children: (o: O, set: (patch: Partial<O>) => void) => ReactNode;
}

function RearrangeTool<O extends object>(props: Props<O>) {
  type Form = O & Common;
  const s = useStyles();
  const range = useTargetRange({ pinned: props.pinned });
  const runner = useRunner();
  const [o, setO] = useState<Form>(() => loadOptions(props.id, { ...props.defaults, wholeSheet: false } as Form));
  useEffect(() => saveOptions(props.id, o), [o]);
  const set = (patch: Partial<O> | Partial<Common>) => setO((prev) => ({ ...prev, ...patch }));
  const copies = !!props.copies?.(o);
  const formats = canSkipHidden();

  const onRun = () =>
    runner.run(async () => {
      const chosen = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!chosen) return { kind: "error", text: t("common.noRange") };
      const target = props.area?.(chosen, o) ?? chosen;
      const problem = target.rows < 1 || target.cols < 1 ? t("rearrange.onlyHeader") : props.problem?.(target, o);
      if (problem) return { kind: "error", text: problem };
      const { count, lostFormulas } = await runRearrange(
        target,
        (grid) => props.order(grid, o),
        { keepFormulas: o.keepFormulas && !copies, keepFormats: formats && o.keepFormats },
        copies ? await props.destination?.(o) : undefined,
      );
      if (!count) return { kind: "info", text: t("common.nothingToDo") };
      const lost = lostFormulas ? ` ${t("rearrange.lostFormulas", { count: lostFormulas })}` : "";
      return { kind: "success", text: `${t(copies ? "rearrange.copied" : "common.done")}${lost} ${t("common.undoHint")}` };
    });

  return (
    <div className={s.form}>
      <Description text={props.description} />
      <RangeField label={t("common.range")} state={range} disabled={o.wholeSheet} />
      <Checkbox label={t("common.wholeSheet")} checked={o.wholeSheet} onChange={(_, d) => set({ wholeSheet: !!d.checked })} />
      <div className={s.section}>{props.children(o, set)}</div>
      <div className={s.section}>
        {!copies && <Checkbox label={t("common.keepFormulas")} checked={o.keepFormulas} onChange={(_, d) => set({ keepFormulas: !!d.checked })} />}
        <Checkbox label={t("rearrange.keepFormats")} disabled={!formats} checked={formats && o.keepFormats} onChange={(_, d) => set({ keepFormats: !!d.checked })} />
      </div>
      <RunBar busy={runner.busy} disabled={!o.wholeSheet && !range.target} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}

const PUSH: PushDirection[] = ["left", "right", "up", "down"];

export function CompactTool() {
  return (
    <RearrangeTool<{ direction: PushDirection }>
      id="compact"
      description={t("compact.description")}
      defaults={{ direction: "up", keepFormulas: true, keepFormats: false }}
      order={(grid, o) => compactOrder(grid.values, o.direction)}
    >
      {(o, set) => (
        <Field label={t("compact.direction")}>
          <RadioGroup value={o.direction} onChange={(_, d) => set({ direction: d.value as PushDirection })}>
            {PUSH.map((x) => (
              <Radio key={x} value={x} label={t(`compact.${x}`)} />
            ))}
          </RadioGroup>
        </Field>
      )}
    </RearrangeTool>
  );
}

function AxisField({ label, value, onChange }: { label: string; value: LineAxis; onChange: (v: LineAxis) => void }) {
  return (
    <Field label={label}>
      <RadioGroup value={value} onChange={(_, d) => onChange(d.value as LineAxis)}>
        <Radio value="rows" label={t("rearrange.rows")} />
        <Radio value="columns" label={t("rearrange.columns")} />
      </RadioGroup>
    </Field>
  );
}

export function MirrorTool() {
  return (
    <RearrangeTool<{ axis: LineAxis; grouped: boolean; group: number }>
      id="mirror"
      description={t("mirror.description")}
      defaults={{ axis: "columns", grouped: false, group: 2, keepFormulas: true, keepFormats: true }}
      order={(grid, o) => mirrorOrder(grid.values.length, grid.values[0].length, o.axis, o.grouped ? o.group : 1)}
      problem={(r, o) => (o.grouped && (o.axis === "rows" ? r.rows : r.cols) % o.group ? t(`mirror.notMultiple.${o.axis}`, { count: o.axis === "rows" ? r.rows : r.cols, group: o.group }) : undefined)}
    >
      {(o, set) => (
        <>
          <AxisField label={t("mirror.axis")} value={o.axis} onChange={(axis) => set({ axis })} />
          <Checkbox label={t("mirror.grouped")} checked={o.grouped} onChange={(_, d) => set({ grouped: !!d.checked })} />
          {o.grouped && <NumberField label={t(`mirror.group.${o.axis}`)} value={o.group} min={2} max={1000} onChange={(group) => set({ group })} />}
        </>
      )}
    </RearrangeTool>
  );
}

export function RandomSortTool() {
  return (
    <RearrangeTool<{ axis: LineAxis; header: number }>
      id="randomSort"
      description={t("randomSort.description")}
      defaults={{ axis: "rows", header: 1, keepFormulas: true, keepFormats: true }}
      area={(r, o) => (o.axis === "rows" ? { ...r, row: r.row + o.header, rows: r.rows - o.header } : { ...r, col: r.col + o.header, cols: r.cols - o.header })}
      order={(grid, o) => randomLinesOrder(grid.values.length, grid.values[0].length, o.axis)}
    >
      {(o, set) => (
        <>
          <AxisField label={t("randomSort.axis")} value={o.axis} onChange={(axis) => set({ axis })} />
          <NumberField label={t(`insert.header.${o.axis}`)} value={o.header} min={0} max={1000} onChange={(header) => set({ header })} />
        </>
      )}
    </RearrangeTool>
  );
}

export function ShuffleTool() {
  const s = useStyles();
  const [dest, setDest] = useState("");
  // Il consenso a sovrascrivere vale solo per la destinazione corrente
  const [overwrite, setOverwrite] = useState(false);
  const changeDest = (v: string) => {
    setDest(v);
    setOverwrite(false);
  };
  return (
    <RearrangeTool<{ elsewhere: boolean }>
      id="shuffle"
      description={t("shuffle.description")}
      defaults={{ elsewhere: false, keepFormulas: true, keepFormats: false }}
      pinned
      order={(grid) => shuffleOrder(grid.values.length, grid.values[0].length)}
      copies={(o) => o.elsewhere}
      problem={(_, o) => (o.elsewhere && !dest.trim() ? t("copyVisible.noDest") : undefined)}
      destination={async () => {
        const cell = await cellFromAddress(dest).catch(() => {
          throw new Error(t("copyVisible.badDest"));
        });
        return { cell, overwrite };
      }}
    >
      {(o, set) => (
        <>
          <Description text={t("copyVisible.sourceHint")} />
          <Field label={t("shuffle.output")}>
            <RadioGroup value={o.elsewhere ? "elsewhere" : "inPlace"} onChange={(_, d) => set({ elsewhere: d.value === "elsewhere" })}>
              <Radio value="inPlace" label={t("shuffle.inPlace")} />
              <Radio value="elsewhere" label={t("shuffle.elsewhere")} />
            </RadioGroup>
          </Field>
          {o.elsewhere && (
            <>
              <div className={s.row}>
                <Field label={t("copyVisible.dest")} className={s.grow}>
                  <Input value={dest} placeholder="Foglio2!A1" onChange={(_, d) => changeDest(d.value)} />
                </Field>
                <Button onClick={() => void selectedCellAddress().then(changeDest, () => undefined)}>{t("common.useSelection")}</Button>
              </div>
              <Text size={200}>{t("shuffle.values")}</Text>
              <Checkbox label={t("copyVisible.overwrite")} checked={overwrite} onChange={(_, d) => setOverwrite(!!d.checked)} />
            </>
          )}
        </>
      )}
    </RearrangeTool>
  );
}
