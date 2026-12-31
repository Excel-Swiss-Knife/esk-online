import { useEffect, useMemo, useState } from "react";
import { Button, Checkbox, Dropdown, Field, Input, Option, Text } from "@fluentui/react-components";
import { buildSplitPreview, encodeDelimiterForList, planSplitPreview, SPECIAL_TOKENS, type Matrix, type SpecialTokenKind, type SplitOptions } from "@esk/core";
import { loadValues, type PreviewData } from "../excel/grid";
import { runSplit } from "../excel/tools";
import { t, type TextKey } from "../i18n";
import { recorded } from "../recording";
import { loadOptions, saveOptions } from "../store";
import { Description, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { PreviewPanel, usePreviewData } from "./Preview";

const DEFAULTS: SplitOptions = { delimiters: [], deleteDelims: true, keepOriginal: false, insertCols: true, overwrite: false };
const SPECIALS: SpecialTokenKind[] = ["space", "tab", "crlf"];

/** Righe lette per l'anteprima: con i pezzi a destra si legge anche l'area di destinazione. */
const PREVIEW_CELLS = 5000;

/** Anteprima della divisione. Se non si inseriscono colonne serve sapere che cosa c'è già nella destinazione. */
function useSplitPreview(data: PreviewData | null, o: SplitOptions) {
  const plan = useMemo(() => (data && data.target.cols === 1 && o.delimiters.length ? planSplitPreview(data.grid, o) : null), [data, o]);
  const [existing, setExisting] = useState<{ data: PreviewData; offset: number; cols: number; values: Matrix } | null>(null);
  const offset = plan?.targetColOffset ?? 0;
  const cols = plan?.tokensMax ?? 0;
  const needed = !!plan && !o.insertCols && offset + cols > 1;
  const ready = existing?.data === data && existing?.offset === offset && existing.cols === cols;

  useEffect(() => {
    if (!data || !needed || ready) return;
    let alive = true;
    const { target, grid } = data;
    loadValues(target.sheet, { row: target.row, col: target.col + offset, rows: grid.values.length, cols })
      .then((values) => alive && setExisting({ data, offset, cols, values }))
      .catch(() => {});
    return () => {
      alive = false;
    };
  }, [data, needed, ready, offset, cols]);

  return useMemo(
    () => (data && plan && (!needed || ready) ? buildSplitPreview(data.grid, plan, o, data.target, needed ? existing?.values : undefined) : null),
    [data, plan, o, needed, ready, existing],
  );
}

export function SplitTool() {
  const s = useStyles();
  const range = useTargetRange({ singleColumn: true });
  const runner = useRunner();
  const [o, setO] = useState<SplitOptions>(() => loadOptions("split", DEFAULTS));
  useEffect(() => saveOptions("split", o), [o]);
  const set = (patch: Partial<SplitOptions>) => setO((prev) => ({ ...prev, ...patch }));

  const [delim, setDelim] = useState("");
  const [special, setSpecial] = useState<SpecialTokenKind>("space");
  const [selected, setSelected] = useState<string[]>([]);
  const [warning, setWarning] = useState("");

  const addDelimiter = (raw: string) => {
    setWarning("");
    if (!raw) return setWarning(t("split.emptyDelimiter"));
    const item = encodeDelimiterForList(raw);
    if (o.delimiters.includes(item)) return setWarning(t("split.duplicateDelimiter"));
    set({ delimiters: [...o.delimiters, item].sort() });
    setDelim("");
  };

  const oneColumn = range.target?.cols === 1;
  const valid = !!range.target && oneColumn && o.delimiters.length > 0;

  const { data, refresh } = usePreviewData(range.target, { maxCells: PREVIEW_CELLS });
  const preview = useSplitPreview(data, o);
  const summary: string[] = [];
  if (preview) {
    const p = preview;
    summary.push(p.cols > 1 ? t("split.preview.cols", { cols: p.cols, first: p.firstCol, last: p.lastCol }) : t("split.preview.noSplit"));
    if (p.insertedCols) summary.push(t(p.insertedCols === 1 ? "split.preview.inserted1" : "split.preview.inserted", { count: p.insertedCols }));
    if (p.overwritten) summary.push(t("split.preview.overwritten", { count: p.overwritten }));
    if (p.skipped) summary.push(t("split.preview.skipped", { count: p.skipped }));
  }

  const onRun = () =>
    runner.run(async () => {
      if (!range.target || !oneColumn) return { kind: "error", text: t("split.oneColumn") };
      const { target } = range;
      const r = await recorded({ tool: "split", options: o, target }, () => runSplit(target, o));
      refresh();
      const parts = [t("split.result", { cols: r.cols, rows: r.rows })];
      if (r.insertedCols) parts.push(t("split.inserted", { count: r.insertedCols }));
      parts.push(t("common.undoHint"));
      return { kind: "success", text: parts.join(" ") };
    });

  return (
    <div className={s.form}>
      <Description text={t("split.description")} />
      <RangeField label={t("split.range")} state={range} />
      {range.target && !oneColumn && <Text size={200}>{t("split.oneColumn")}</Text>}

      <div className={s.section}>
        <Text weight="semibold">{t("split.delimiters")}</Text>
        <div className={s.row}>
          <Field label={t("split.delimiter")} className={s.grow}>
            <Input value={delim} onChange={(_, d) => setDelim(d.value)} onKeyDown={(e) => e.key === "Enter" && addDelimiter(delim)} />
          </Field>
          <Button onClick={() => addDelimiter(delim)}>{t("split.addDelimiter")}</Button>
        </div>
        <div className={s.row}>
          <Field label={t("split.special")} className={s.grow}>
            <Dropdown
              value={t(`split.special.${special}` as TextKey)}
              selectedOptions={[special]}
              onOptionSelect={(_, d) => setSpecial(d.optionValue as SpecialTokenKind)}
            >
              {SPECIALS.map((k) => (
                <Option key={k} value={k}>
                  {t(`split.special.${k}` as TextKey)}
                </Option>
              ))}
            </Dropdown>
          </Field>
          <Button onClick={() => addDelimiter(SPECIAL_TOKENS[special])}>{t("split.addSpecial")}</Button>
        </div>
        {warning && <Text size={200}>{warning}</Text>}
        <div className={s.list}>
          {o.delimiters.map((d) => (
            <Checkbox
              key={d}
              label={d}
              checked={selected.includes(d)}
              onChange={(_, e) => setSelected((prev) => (e.checked ? [...prev, d] : prev.filter((x) => x !== d)))}
            />
          ))}
        </div>
        <div className={s.row}>
          <Button
            size="small"
            disabled={!selected.length}
            onClick={() => {
              set({ delimiters: o.delimiters.filter((d) => !selected.includes(d)) });
              setSelected([]);
            }}
          >
            {t("split.remove")}
          </Button>
          <Button size="small" disabled={!o.delimiters.length} onClick={() => set({ delimiters: [] })}>
            {t("split.clear")}
          </Button>
        </div>
      </div>

      <div className={s.section}>
        <Text weight="semibold">{t("common.options")}</Text>
        <Checkbox label={t("split.deleteDelims")} checked={o.deleteDelims} onChange={(_, d) => set({ deleteDelims: !!d.checked })} />
        <Checkbox
          label={t("split.insertCols")}
          checked={o.insertCols}
          onChange={(_, d) => set({ insertCols: !!d.checked, overwrite: d.checked ? false : o.overwrite })}
        />
        <Checkbox label={t("split.keepOriginal")} checked={o.keepOriginal} onChange={(_, d) => set({ keepOriginal: !!d.checked })} />
        <Checkbox
          label={t("split.overwrite")}
          disabled={o.insertCols}
          checked={o.overwrite}
          onChange={(_, d) => set({ overwrite: !!d.checked })}
        />
      </div>

      <PreviewPanel
        data={data}
        table={preview?.table}
        summary={summary}
        warning={!!preview && preview.overwritten + preview.skipped > 0}
        problem={o.delimiters.length ? undefined : t("split.noDelimiters")}
      />
      <RunBar busy={runner.busy} disabled={!valid} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
