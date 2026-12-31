import { useEffect, useMemo, useState } from "react";
import { Field, Input, Radio, RadioGroup } from "@fluentui/react-components";
import { PREVIEW_ROWS, buildRandomFillPreview, randomFill, randomFillChoices, seededRandom, type RandomFillOptions } from "@esk/core";
import { MAX_RANDOM_CELLS, runRandomFill } from "../excel/cellContents";
import type { TargetRange } from "../excel/range";
import { getLanguage, t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, IgnoreHidden, NumberField, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { PreviewPanel, ShuffleAgain, usePreviewData, useSeed } from "./Preview";

type Form = Omit<RandomFillOptions, "min" | "max"> & { min: string; max: string; ignoreHidden: boolean };
const DEFAULTS: Form = { min: "1", max: "100", decimals: 0, unique: "none", ignoreHidden: false };
const UNIQUE = ["none", "all", "row"] as const;

const toNumber = (s: string) => (/^\s*-?\d+([.,]\d+)?\s*$/.test(s) ? Number(s.replace(",", ".")) : NaN);

export function RandomFillTool() {
  const s = useStyles();
  // Si riempiono proprio le celle selezionate, anche in un foglio vuoto
  const range = useTargetRange({ clip: "none", expandSingleCell: false });
  const runner = useRunner();
  const [o, setO] = useState<Form>(() => loadOptions("randomFill", DEFAULTS));
  useEffect(() => saveOptions("randomFill", o), [o]);
  const set = (patch: Partial<Form>) => setO((prev) => ({ ...prev, ...patch }));

  const options: RandomFillOptions = { min: toNumber(o.min), max: toNumber(o.max), decimals: o.decimals, unique: o.unique };
  /** Perché non si può riempire l'intervallo con queste impostazioni. */
  const problemOf = (target: TargetRange): string | undefined => {
    const choices = randomFillChoices(options);
    if (!choices) return t("randomFill.badRange");
    const cells = target.rows * target.cols;
    if (cells > MAX_RANDOM_CELLS) return t("randomFill.tooMany", { max: MAX_RANDOM_CELLS.toLocaleString(getLanguage()) });
    const needed = o.unique === "all" ? cells : o.unique === "row" ? target.cols : 0;
    return needed > choices ? t("randomFill.notEnough", { choices, needed }) : undefined;
  };

  const [seed, reseed] = useSeed();
  const { data, refresh } = usePreviewData(range.target, { ignoreHidden: o.ignoreHidden });
  const problem = data ? problemOf(data.target) : undefined;
  const preview = useMemo(() => {
    if (!data || problem) return null;
    // Con lo stesso seme le prime righe sono uguali a quelle che scriverà l'esecuzione
    const numbers = randomFill(Math.min(PREVIEW_ROWS, data.target.rows), data.target.cols, options, seededRandom(seed));
    return buildRandomFillPreview(data.grid, numbers, o.decimals, data.target.rows, data.target);
  }, [data, o, seed, problem]);
  // Se i dati letti non sono tutti il numero sarebbe sbagliato, ma l'avviso serve lo stesso
  const overwritten = preview?.overwritten ? [data?.onlyRows === undefined ? t("common.preview.willOverwrite", { count: preview.overwritten }) : t("randomFill.preview.overwrites")] : [];

  const onRun = () =>
    runner.run(async () => {
      const { target } = range;
      if (!target) return { kind: "error", text: t("common.noRange") };
      const wrong = problemOf(target);
      if (wrong) return { kind: "error", text: wrong };
      const count = await runRandomFill(target, options, o.ignoreHidden, seededRandom(seed));
      reseed();
      refresh();
      return { kind: "success", text: `${t("randomFill.done", { count })} ${t("common.undoHint")}` };
    });

  return (
    <div className={s.form}>
      <Description text={t("randomFill.description")} />
      <RangeField label={t("randomFill.range")} state={range} />
      <Field label={t("randomFill.min")}>
        <Input value={o.min} style={{ width: "120px" }} onChange={(_, d) => set({ min: d.value })} />
      </Field>
      <Field label={t("randomFill.max")}>
        <Input value={o.max} style={{ width: "120px" }} onChange={(_, d) => set({ max: d.value })} />
      </Field>
      <NumberField label={t("randomFill.decimals")} value={o.decimals} min={0} max={9} onChange={(decimals) => set({ decimals })} />
      <Field label={t("randomFill.unique")}>
        <RadioGroup value={o.unique} onChange={(_, d) => set({ unique: d.value as Form["unique"] })}>
          {UNIQUE.map((x) => (
            <Radio key={x} value={x} label={t(`randomFill.unique.${x}`)} />
          ))}
        </RadioGroup>
      </Field>
      <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => set({ ignoreHidden })} />
      <PreviewPanel
        data={null}
        table={preview?.table}
        summary={[t("common.preview.same"), ...overwritten]}
        warning={overwritten.length > 0}
        problem={problem}
        action={<ShuffleAgain onClick={reseed} />}
      />
      <RunBar busy={runner.busy} disabled={!range.target} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
