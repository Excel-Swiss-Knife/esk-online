import { useEffect, useMemo, useState } from "react";
import { Checkbox, Field, Input, Radio, RadioGroup, Text } from "@fluentui/react-components";
import { buildUnpivotPreview, guessUnpivotShape, unpivot, unpivotSize, type UnpivotOptions } from "@esk/core";
import { SHEET_ROWS, cellFromAddress } from "../excel/range";
import { runUnpivot } from "../excel/unpivot";
import { t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, IgnoreHidden, NumberField, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { OutputField } from "./OutputField";
import { PreviewPanel, useDestination, usePreviewData } from "./Preview";

type Form = Pick<UnpivotOptions, "excludeEmpty" | "fillHeaders" | "order"> & { wholeSheet: boolean; ignoreHidden: boolean; newSheet: boolean; overwrite: boolean };
const DEFAULTS: Form = { wholeSheet: false, ignoreHidden: false, excludeEmpty: true, fillHeaders: true, order: "rows", newSheet: true, overwrite: false };
const ORDERS = ["rows", "columns", "sorted"] as const;
const MAX_HEADER_ROWS = 10;

/** Struttura scelta dall'utente per un intervallo; finché manca vale quella proposta. */
interface Shape {
  key: string;
  fixedCols?: number;
  headerRows?: number;
}

export function UnpivotTool() {
  const s = useStyles();
  const range = useTargetRange({ pinned: true });
  const runner = useRunner();
  const [dest, setDest] = useState("");
  const [o, setO] = useState<Form>(() => loadOptions("unpivot", DEFAULTS));
  useEffect(() => saveOptions("unpivot", { ...o, overwrite: false }), [o]);
  const set = (patch: Partial<Form>) => setO((prev) => ({ ...prev, ...patch }));
  const [names, setNames] = useState<string[]>([]);
  const [valueName, setValueName] = useState(t("unpivot.valueDefault"));
  const [chosen, setChosen] = useState<Shape>({ key: "" });

  const { data, refresh } = usePreviewData(range.target, { wholeSheet: o.wholeSheet, ignoreHidden: o.ignoreHidden });
  const target = data?.target;
  const key = target ? `${target.sheet}!${target.address}` : "";
  const guess = useMemo(() => (data ? guessUnpivotShape(data.grid) : { fixedCols: 1, headerRows: 1 }), [data]);
  const own = chosen.key === key ? chosen : undefined;
  const maxFixed = Math.max(0, (target?.cols ?? 1) - 1);
  const maxHeader = Math.min(MAX_HEADER_ROWS, Math.max(1, (target?.rows ?? 2) - 1));
  const fixedCols = Math.min(maxFixed, own?.fixedCols ?? guess.fixedCols);
  const headerRows = Math.min(maxHeader, own?.headerRows ?? guess.headerRows);
  const choose = (patch: Partial<Shape>) => setChosen({ ...own, ...patch, key });

  const variableNames = useMemo(() => Array.from({ length: headerRows }, (_, i) => names[i] ?? t("unpivot.variableDefault", { n: i + 1 })), [names, headerRows]);
  const options = useMemo<UnpivotOptions>(
    () => ({ fixedCols, headerRows, variableNames, valueName, excludeEmpty: o.excludeEmpty, fillHeaders: o.fillHeaders, order: o.order }),
    [fixedCols, headerRows, variableNames, valueName, o.excludeEmpty, o.fillHeaders, o.order],
  );

  const enough = !!target && target.rows > 1;
  const preview = useMemo(() => {
    if (!data || data.target.rows < 2 || data.grid.values.length <= options.headerRows) return null;
    const result = unpivot(data.grid, options);
    return { table: buildUnpivotPreview(result, options.fixedCols), rows: result.rows.length, excluded: result.excluded };
  }, [data, options]);
  const summary: string[] = [];
  if (preview && target) {
    if (data.onlyRows === undefined) {
      summary.push(t("unpivot.preview.rows", { count: preview.rows }));
      if (preview.excluded) summary.push(t("unpivot.preview.excluded", { count: preview.excluded }));
    } else summary.push(t("unpivot.preview.max", { count: unpivotSize(target.rows, target.cols, options) }));
  }
  const tooMany = !!preview && data?.onlyRows === undefined && preview.rows >= SHEET_ROWS;
  if (tooMany) summary.push(t("unpivot.noRoom", { count: preview.rows + 1 }));

  const size = preview && data?.onlyRows === undefined && !tooMany ? { rows: preview.rows + 1, cols: fixedCols + headerRows + 1 } : null;
  const { notes } = useDestination(o.newSheet ? null : dest, size, o.overwrite);
  summary.push(...notes);

  // Subito dopo un cambio di intervallo la struttura proposta riguarda ancora quello precedente
  const ready = enough && (o.wholeSheet || target === range.target);

  const onRun = () =>
    runner.run(async () => {
      if (!target) return { kind: "error", text: t("common.noRange") };
      const cell = o.newSheet ? null : await cellFromAddress(dest).catch(() => undefined);
      if (cell === undefined) return { kind: "error", text: t("copyVisible.badDest") };
      const r = await runUnpivot(target, cell, { ...options, ignoreHidden: o.ignoreHidden, overwrite: o.overwrite });
      refresh();
      return { kind: "success", text: [t("unpivot.done", { count: r.count, sheet: r.sheet }), ...(r.excluded ? [t("unpivot.preview.excluded", { count: r.excluded })] : [])].join(" ") };
    });

  return (
    <div className={s.form}>
      <Description text={t("unpivot.description")} />
      <RangeField label={t("common.range")} state={range} disabled={o.wholeSheet} />
      <Checkbox label={t("common.wholeSheet")} checked={o.wholeSheet} onChange={(_, d) => set({ wholeSheet: !!d.checked })} />

      <div className={s.section}>
        <Text weight="semibold">{t("unpivot.shape")}</Text>
        <NumberField label={t("unpivot.fixedCols")} value={fixedCols} min={0} max={maxFixed} disabled={!enough} onChange={(v) => choose({ fixedCols: v })} />
        <NumberField label={t("unpivot.headerRows")} value={headerRows} min={1} max={maxHeader} disabled={!enough} onChange={(v) => choose({ headerRows: v })} />
        {headerRows > 1 && <Checkbox label={t("unpivot.fillHeaders")} checked={o.fillHeaders} onChange={(_, d) => set({ fillHeaders: !!d.checked })} />}
      </div>

      <div className={s.section}>
        <Text weight="semibold">{t("unpivot.names")}</Text>
        {variableNames.map((name, i) => (
          <Field key={i} label={headerRows === 1 ? t("unpivot.variable1") : t("unpivot.variable", { n: i + 1 })}>
            <Input value={name} onChange={(_, d) => setNames(Object.assign([...variableNames], { [i]: d.value }))} />
          </Field>
        ))}
        <Field label={t("unpivot.value")}>
          <Input value={valueName} onChange={(_, d) => setValueName(d.value)} />
        </Field>
      </div>

      <div className={s.section}>
        <Text weight="semibold">{t("common.options")}</Text>
        <Checkbox label={t("unpivot.excludeEmpty")} checked={o.excludeEmpty} onChange={(_, d) => set({ excludeEmpty: !!d.checked })} />
        <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => set({ ignoreHidden })} />
        <Field label={t("unpivot.order")}>
          <RadioGroup value={o.order} onChange={(_, d) => set({ order: d.value as Form["order"] })}>
            {ORDERS.map((x) => (
              <Radio key={x} value={x} label={t(`unpivot.order.${x}`)} />
            ))}
          </RadioGroup>
        </Field>
      </div>

      <OutputField
        label={t("unpivot.output")}
        newSheet={o.newSheet}
        dest={dest}
        overwrite={o.overwrite}
        onChange={set}
        onDest={(v) => {
          setDest(v);
          set({ overwrite: false });
        }}
      />

      <PreviewPanel data={data} table={preview?.table} summary={summary} warning={tooMany || notes.length > 0} problem={target && !enough ? t("unpivot.tooSmall") : undefined} />
      <RunBar busy={runner.busy} disabled={!ready || (!o.newSheet && !dest.trim())} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
