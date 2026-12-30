/** Maschere di Compatta, Specchia, Ordina in modo casuale e Mescola. */
import { useEffect, useMemo, useState, type ReactNode } from "react";
import { Button, Checkbox, Field, Input, Radio, RadioGroup, Text } from "@fluentui/react-components";
import { buildRearrangePreview, compactOrder, mirrorOrder, randomLinesOrder, seededRandom, shuffleOrder, sliceGrid, type Grid, type LineAxis, type PushDirection } from "@esk/core";
import { canSkipHidden } from "../excel/grid";
import { cellFromAddress, selectedCellAddress, usedRangeOfActiveSheet, type TargetRange } from "../excel/range";
import { countLostFormulas, readRearrangeContext, runRearrange, type RearrangeRunOptions } from "../excel/rearrange";
import { ToolError } from "../excel/errors";
import { t } from "../i18n";
import { loadOptions, saveOptions, type ToolId } from "../store";
import { Description, NumberField, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { PreviewPanel, ShuffleAgain, useDestination, useLive, usePreviewData, useSeed } from "./Preview";

type Common = RearrangeRunOptions & { wholeSheet: boolean };

interface Props<O extends object> {
  id: ToolId;
  description: string;
  defaults: O & RearrangeRunOptions;
  /** Parte dell'intervallo da elaborare, ad esempio senza intestazioni. */
  area?: (target: TargetRange, o: O) => TargetRange;
  /** @param rnd numeri casuali, uguali nell'anteprima e nell'esecuzione */
  order: (grid: Grid, o: O, rnd: () => number) => number[];
  random?: boolean;
  /** Verso delle linee, se si spostano righe o colonne intere. */
  axis?: (o: O) => LineAxis;
  /** Il risultato di una riga non dipende dalle altre: l'anteprima è giusta anche leggendo solo le prime. */
  byRow?: (o: O) => boolean;
  problem?: (target: TargetRange, o: O) => string | undefined;
  /** Destinazione, se il risultato va altrove. */
  destination?: { address: string; overwrite: boolean };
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

  const [seed, reseed] = useSeed();
  const { data, refresh } = usePreviewData(range.target, { wholeSheet: o.wholeSheet });
  const area = useMemo(() => data && (props.area?.(data.target, o) ?? data.target), [data, o]);
  const empty = !!area && (area.rows < 1 || area.cols < 1);
  const partial = data?.onlyRows !== undefined;
  const problem = !area ? undefined : empty ? t("rearrange.onlyHeader") : (props.problem?.(area, o) ?? (partial && !props.byRow?.(o) ? t("rearrange.tooLarge") : undefined));
  const { value: context } = useLive(async () => (area && !empty && !copies ? readRearrangeContext(area) : null), [area?.sheet, area?.row, area?.col, area?.rows, area?.cols, copies]);
  const dest = useDestination(copies ? (props.destination?.address ?? null) : null, area && !empty ? area : null, !!props.destination?.overwrite);
  const preview = useMemo(() => {
    if (!data || !area || problem) return null;
    const [row, col] = [area.row - data.target.row, area.col - data.target.col];
    const rows = Math.min(area.rows, data.grid.values.length - row);
    if (rows < 1) return null;
    const grid = sliceGrid(data.grid, { row, col, rows, cols: area.cols });
    const from = props.order(grid, o, seededRandom(seed));
    const lost = context && !context.merged && o.keepFormulas && !copies && !partial ? countLostFormulas(grid, from, area, context) : 0;
    return { lost, same: from.every((x, i) => x === i), table: buildRearrangePreview(grid, from, area, props.axis?.(o), dest.cell ?? area) };
  }, [data, area, problem, o, seed, context, dest.cell?.row, dest.cell?.col]);
  const warnings = [...(preview?.lost ? [t("common.preview.lostFormulas", { count: preview.lost })] : []), ...dest.notes];
  const summary = [...(preview?.same && !copies ? [t("common.nothingToDo")] : props.random ? [t("common.preview.same")] : []), ...warnings];

  const onRun = () =>
    runner.run(async () => {
      const chosen = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!chosen) return { kind: "error", text: t("common.noRange") };
      const target = props.area?.(chosen, o) ?? chosen;
      const wrong = target.rows < 1 || target.cols < 1 ? t("rearrange.onlyHeader") : props.problem?.(target, o);
      if (wrong) return { kind: "error", text: wrong };
      const { address = "", overwrite = false } = props.destination ?? {};
      if (copies && !address.trim()) return { kind: "error", text: t("copyVisible.noDest") };
      const cell = copies
        ? await cellFromAddress(address).catch(() => {
            throw new ToolError("copyVisible.badDest");
          })
        : undefined;
      const { count, lostFormulas } = await runRearrange(
        target,
        (grid) => props.order(grid, o, seededRandom(seed)),
        { keepFormulas: o.keepFormulas && !copies, keepFormats: formats && o.keepFormats },
        cell && { cell, overwrite },
      );
      if (props.random) reseed();
      refresh();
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
      <PreviewPanel
        data={data}
        table={preview?.table}
        summary={summary}
        warning={warnings.length > 0}
        problem={problem ?? (context?.merged && !copies ? t("rearrange.merged") : undefined)}
        action={props.random && <ShuffleAgain onClick={reseed} />}
      />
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
      byRow={(o) => o.direction === "left" || o.direction === "right"}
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
      axis={(o) => o.axis}
      byRow={(o) => o.axis === "columns"}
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
      order={(grid, o, rnd) => randomLinesOrder(grid.values.length, grid.values[0].length, o.axis, rnd)}
      random
      axis={(o) => o.axis}
      byRow={(o) => o.axis === "columns"}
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
      order={(grid, _, rnd) => shuffleOrder(grid.values.length, grid.values[0].length, rnd)}
      random
      copies={(o) => o.elsewhere}
      destination={{ address: dest, overwrite }}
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
