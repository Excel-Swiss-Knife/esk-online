import { useEffect, useMemo, useState } from "react";
import { Checkbox, Dropdown, Field, Input, Option, Radio, RadioGroup } from "@fluentui/react-components";
import { COPY_FORMATS, copyAs, type CopyAsOptions, type CopyFormat, type Grid } from "@esk/core";
import { loadPreview, loadWholeGrid, type PreviewData } from "../excel/grid";
import { resized, type TargetRange } from "../excel/range";
import { getLanguage, t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, IgnoreHidden, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { copyText } from "../clipboard";
import { download, timestamp } from "./files";
import { PreviewPanel, useLive } from "./Preview";
import { TextResult } from "./TextResult";

const DELIMITERS = { tab: "\t", semicolon: ";", comma: ",", pipe: "|", other: "" } as const;
type DelimiterKey = keyof typeof DELIMITERS;
const DELIMITER_KEYS = Object.keys(DELIMITERS) as DelimiterKey[];
const HEADERS = ["first", "above", "none"] as const;
const PREVIEW_ROWS = 5;

type Form = Omit<CopyAsOptions, "delimiter"> & { delimiter: DelimiterKey; otherDelimiter: string; ignoreHidden: boolean };
const defaults = (): Form => ({
  format: "delimited",
  // Quello che Excel si aspetta in un CSV con le impostazioni di ogni lingua
  delimiter: getLanguage() === "it" ? "semicolon" : "comma",
  otherDelimiter: "",
  alwaysQuote: false,
  header: "first",
  displayed: false,
  rowSeparator: "-",
  columnSeparator: "|",
  padding: true,
  ignoreHidden: true,
});

const TYPES: Record<string, string> = { csv: "text/csv", tsv: "text/tab-separated-values", md: "text/markdown", json: "application/json", txt: "text/plain" };
const extension = (format: CopyFormat, delimiter: string) =>
  format === "delimited" ? (delimiter === "\t" ? "tsv" : "csv") : format === "markdown" ? "md" : format === "ascii" ? "txt" : "json";

/** Le intestazioni si leggono anche se la loro riga è nascosta. */
const loadAbove = (target: TargetRange) => loadWholeGrid(resized(target, { row: target.row - 1, rows: 1 }), false);

export function CopyAsTool() {
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const [o, setO] = useState<Form>(() => loadOptions("copyAs", defaults()));
  useEffect(() => saveOptions("copyAs", o), [o]);
  const set = (patch: Partial<Form>) => setO((prev) => ({ ...prev, ...patch }));
  const [text, setText] = useState("");

  const titled = o.format === "markdown" || o.format === "jsonObjects";
  const above = titled && o.header === "above";
  const rowsText = (count: number) => t(titled ? "copyAs.dataRows" : "copyAs.rows", { count });
  const options = useMemo<CopyAsOptions>(() => ({ ...o, delimiter: o.delimiter === "other" ? o.otherDelimiter : DELIMITERS[o.delimiter] }), [o]);

  const { target } = range;
  const { value } = useLive<{ data: PreviewData; above?: Grid }>(async () => {
    if (!target) return null;
    const data = await loadPreview(target, o.ignoreHidden);
    return { data, ...(above && target.row > 0 ? { above: await loadAbove(target) } : {}) };
  }, [target, o.ignoreHidden, above]);
  const data = value?.data;

  const problem = !target
    ? undefined
    : o.format === "delimited" && !options.delimiter
      ? t("copyAs.noDelimiter")
      : o.format === "delimited" && options.delimiter.includes('"')
        ? t("copyAs.badDelimiter")
        : above && target.row === 0
          ? t("copyAs.noRowAbove")
          : undefined;
  const preview = useMemo(() => {
    if (!value || problem) return null;
    const { grid, target, onlyRows } = value.data;
    const total = onlyRows === undefined ? copyAs(grid, options, value.above).rows : undefined;
    return { ...copyAs(grid, options, value.above, PREVIEW_ROWS), total, target };
  }, [value, options, problem]);
  const summary = !preview
    ? []
    : [
        ...(preview.total !== undefined ? [rowsText(preview.total)] : []),
        ...(preview.total === undefined || preview.total > PREVIEW_ROWS ? [t("copyAs.preview.first")] : []),
      ];
  const empty = preview?.rows === 0 && preview.total !== undefined ? t("copyAs.noRows") : undefined;

  // Il testo già generato non vale più se cambia qualcosa
  const { setOutcome } = runner;
  useEffect(() => {
    setText("");
    setOutcome(null);
  }, [value, options, setOutcome]);

  const onRun = () =>
    runner.run(async () => {
      if (!target) return { kind: "error", text: t("common.noRange") };
      setText("");
      const grid = await loadWholeGrid(target, o.ignoreHidden);
      const r = copyAs(grid, options, above ? await loadAbove(target) : undefined);
      if (!r.rows) return { kind: "error", text: t("copyAs.noRows") };
      setText(r.text);
      const copied = await copyText(r.text);
      return { kind: "success", text: `${t(copied ? "copyAs.done" : "copyAs.ready")} ${rowsText(r.rows)}` };
    });

  const ext = extension(o.format, options.delimiter);
  // Excel riconosce UTF-8 nei file CSV solo dal BOM
  const save = () => download(`esk_${timestamp()}.${ext}`, (o.format === "delimited" ? "\ufeff" : "") + text, TYPES[ext]);

  return (
    <div className={s.form}>
      <Description text={t("copyAs.description")} />
      <RangeField label={t("common.range")} state={range} />
      <Field label={t("copyAs.format")}>
        <RadioGroup value={o.format} onChange={(_, d) => set({ format: d.value as CopyFormat })}>
          {COPY_FORMATS.map((x) => (
            <Radio key={x} value={x} label={t(`copyAs.format.${x}`)} />
          ))}
        </RadioGroup>
      </Field>
      {o.format === "delimited" && (
        <>
          <Field label={t("copyAs.delimiter")}>
            <Dropdown value={t(`copyAs.delimiter.${o.delimiter}`)} selectedOptions={[o.delimiter]} onOptionSelect={(_, d) => set({ delimiter: d.optionValue as DelimiterKey })}>
              {DELIMITER_KEYS.map((x) => (
                <Option key={x} value={x}>
                  {t(`copyAs.delimiter.${x}`)}
                </Option>
              ))}
            </Dropdown>
          </Field>
          {o.delimiter === "other" && (
            <Field label={t("copyAs.otherDelimiter")}>
              <Input value={o.otherDelimiter} style={{ width: "120px" }} onChange={(_, d) => set({ otherDelimiter: d.value.replace(/[\r\n]/g, "") })} />
            </Field>
          )}
          <Checkbox label={t("copyAs.alwaysQuote")} checked={o.alwaysQuote} onChange={(_, d) => set({ alwaysQuote: !!d.checked })} />
        </>
      )}
      {titled && (
        <Field label={t("copyAs.header")}>
          <RadioGroup value={o.header} onChange={(_, d) => set({ header: d.value as Form["header"] })}>
            {HEADERS.map((x) => (
              <Radio key={x} value={x} label={t(`copyAs.header.${x}`)} />
            ))}
          </RadioGroup>
        </Field>
      )}
      {o.format === "ascii" && (
        <>
          <div className={s.row}>
            {(["rowSeparator", "columnSeparator"] as const).map((key) => (
              <Field key={key} label={t(`copyAs.${key}`)} className={s.grow}>
                <Input value={o[key]} maxLength={1} onChange={(_, d) => set({ [key]: d.value })} />
              </Field>
            ))}
          </div>
          <Description text={t("copyAs.separatorHint")} />
          <Checkbox label={t("copyAs.padding")} checked={o.padding} onChange={(_, d) => set({ padding: !!d.checked })} />
        </>
      )}
      <Checkbox label={t("copyAs.displayed")} checked={o.displayed} onChange={(_, d) => set({ displayed: !!d.checked })} />
      {!o.displayed && <Description text={t("copyAs.displayedHint")} />}
      <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => set({ ignoreHidden })} />
      <PreviewPanel data={data ?? null} code={preview?.text} summary={summary} problem={problem ?? empty} />
      <RunBar busy={runner.busy} disabled={!target || !!problem} onRun={onRun} outcome={runner.outcome} label={t("copyAs.run")} />
      {text && <TextResult label={t("copyAs.result")} text={text} saveLabel={t("copyAs.save", { ext })} onSave={save} />}
    </div>
  );
}
