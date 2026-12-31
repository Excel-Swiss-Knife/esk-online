import { useEffect, useMemo, useState } from "react";
import { Checkbox, Field, Radio, RadioGroup, Text } from "@fluentui/react-components";
import { CHAR_SETS, PREVIEW_ROWS, buildTextFillPreview, randomText, randomTextProblem, seededRandom, type CharSet, type RandomTextOptions } from "@esk/core";
import { maxRandomTextCells, runRandomText } from "../excel/cellContents";
import type { TargetRange } from "../excel/range";
import { getLanguage, t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, IgnoreHidden, NumberField, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { PreviewPanel, ShuffleAgain, usePreviewData, useSeed } from "./Preview";

type Form = RandomTextOptions & { ignoreHidden: boolean };
const SETS = Object.keys(CHAR_SETS) as CharSet[];
const KINDS = ["names", "chars", "lorem"] as const;
const PARTS = ["firstLast", "lastFirst", "first", "last"] as const;
const GENDERS = ["both", "female", "male"] as const;
const LISTS = ["it", "en"] as const;

const defaults = (): Form => ({
  kind: "names",
  sets: ["upper", "lower", "digits"],
  minWords: 1,
  maxWords: 1,
  minChars: 5,
  maxChars: 10,
  parts: "firstLast",
  gender: "both",
  names: getLanguage() === "it" ? "it" : "en",
  minLorem: 50,
  maxLorem: 200,
  startLorem: false,
  ignoreHidden: false,
});

type LimitKey = "minWords" | "maxWords" | "minChars" | "maxChars" | "minLorem" | "maxLorem";

export function RandomTextTool() {
  const s = useStyles();
  // Si riempiono proprio le celle selezionate, anche in un foglio vuoto
  const range = useTargetRange({ clip: "none", expandSingleCell: false });
  const runner = useRunner();
  const [o, setO] = useState<Form>(() => loadOptions("randomText", defaults()));
  useEffect(() => saveOptions("randomText", o), [o]);
  const set = (patch: Partial<Form>) => setO((prev) => ({ ...prev, ...patch }));

  /** Perché non si può riempire l'intervallo con queste impostazioni. */
  const problemOf = (target: TargetRange): string | undefined => {
    const wrong = randomTextProblem(o);
    if (wrong) return t(wrong === "sets" ? "randomText.noSets" : "randomText.badLimits");
    const max = maxRandomTextCells(o);
    return target.rows * target.cols > max ? t("randomText.tooMany", { max: max.toLocaleString(getLanguage()) }) : undefined;
  };

  const [seed, reseed] = useSeed();
  const { data, refresh } = usePreviewData(range.target, { ignoreHidden: o.ignoreHidden });
  const problem = data ? problemOf(data.target) : undefined;
  const preview = useMemo(() => {
    if (!data || problem) return null;
    // Con lo stesso seme le prime righe sono uguali a quelle che scriverà l'esecuzione
    const texts = randomText(Math.min(PREVIEW_ROWS, data.target.rows), data.target.cols, o, seededRandom(seed));
    return buildTextFillPreview(data.grid, texts, data.target.rows, data.target);
  }, [data, o, seed, problem]);
  // Se i dati letti non sono tutti il numero sarebbe sbagliato, ma l'avviso serve lo stesso
  const overwritten = preview?.overwritten ? [data?.onlyRows === undefined ? t("common.preview.willOverwrite", { count: preview.overwritten }) : t("randomFill.preview.overwrites")] : [];

  const onRun = () =>
    runner.run(async () => {
      const { target } = range;
      if (!target) return { kind: "error", text: t("common.noRange") };
      const wrong = problemOf(target);
      if (wrong) return { kind: "error", text: wrong };
      const count = await runRandomText(target, o, o.ignoreHidden, seededRandom(seed));
      reseed();
      refresh();
      return { kind: "success", text: `${t("randomFill.done", { count })} ${t("common.undoHint")}` };
    });

  const limits = (from: LimitKey, to: LimitKey, max: number) => (
    <div className={s.row}>
      <NumberField label={t(`randomText.${from}`)} value={o[from]} min={1} max={max} onChange={(v) => set({ [from]: v })} />
      <NumberField label={t(`randomText.${to}`)} value={o[to]} min={1} max={max} onChange={(v) => set({ [to]: v })} />
    </div>
  );
  const choice = <K extends "kind" | "parts" | "gender" | "names">(key: K, values: readonly Form[K][], label: (x: Form[K]) => string) => (
    <Field label={t(`randomText.${key}`)}>
      <RadioGroup value={o[key]} onChange={(_, d) => set({ [key]: d.value })}>
        {values.map((x) => (
          <Radio key={x} value={x} label={label(x)} />
        ))}
      </RadioGroup>
    </Field>
  );

  return (
    <div className={s.form}>
      <Description text={t("randomText.description")} />
      <RangeField label={t("randomFill.range")} state={range} />
      {choice("kind", KINDS, (x) => t(`randomText.kind.${x}`))}
      {o.kind === "names" && (
        <>
          {choice("parts", PARTS, (x) => t(`randomText.parts.${x}`))}
          {o.parts !== "last" && choice("gender", GENDERS, (x) => t(`randomText.gender.${x}`))}
          {choice("names", LISTS, (x) => t(`randomText.names.${x}`))}
        </>
      )}
      {o.kind === "chars" && (
        <>
          <div className={s.section} role="group" aria-label={t("randomText.sets")}>
            <Text>{t("randomText.sets")}</Text>
            {SETS.map((x) => (
              <Checkbox
                key={x}
                label={t(`randomText.set.${x}`)}
                checked={o.sets.includes(x)}
                onChange={(_, d) => set({ sets: SETS.filter((y) => (y === x ? !!d.checked : o.sets.includes(y))) })}
              />
            ))}
          </div>
          {limits("minWords", "maxWords", 50)}
          {limits("minChars", "maxChars", 100)}
          <Description text={t("randomText.notPasswords")} />
        </>
      )}
      {o.kind === "lorem" && (
        <>
          {limits("minLorem", "maxLorem", 10000)}
          <Checkbox label={t("randomText.startLorem")} checked={o.startLorem} onChange={(_, d) => set({ startLorem: !!d.checked })} />
        </>
      )}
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
