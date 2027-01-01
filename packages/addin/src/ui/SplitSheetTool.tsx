import { useEffect, useMemo, useState } from "react";
import { Button, Checkbox, Field, Input, Radio, RadioGroup, Select, Text, makeStyles, tokens } from "@fluentui/react-components";
import { buildListPreview, type SplitAxis, type ValueGroup } from "@esk/core";
import {
  MAX_SHEETS,
  deleteSheets,
  listGroups,
  listLines,
  openAsWorkbook,
  previewPieces,
  splitToFiles,
  splitToSheets,
  zipFiles,
  type FileFormat,
  type Losses,
  type OutputFile,
  type SheetsOptions,
} from "../excel/splitSheet";
import { explain, placeName } from "../excel/errors";
import { t, usesDecimalComma } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, NumberField, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { PreviewPanel, useLive } from "./Preview";
import { download } from "./files";

interface FormState extends Omit<SheetsOptions, "key" | "selected"> {
  output: "sheets" | "files";
  format: FileFormat;
  separator: string;
  prefix: string;
}

const DEFAULTS: FormState = {
  axis: "rows",
  headers: 1,
  by: "value",
  step: 100,
  dropKey: false,
  output: "sheets",
  keepFormats: true,
  valuesOnly: true,
  pageSetup: false,
  samePosition: false,
  overwrite: false,
  format: "xlsx",
  separator: ";",
  prefix: "",
};

const useFileStyles = makeStyles({
  file: { display: "flex", alignItems: "center", gap: tokens.spacingHorizontalXS },
  name: { flexGrow: 1, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" },
});

const save = (file: OutputFile) => download(file.name, file.data);

function Files({ files, zipName, onError }: { files: OutputFile[]; zipName: string; onError: (e: unknown) => void }) {
  const s = useStyles();
  const fs = useFileStyles();
  const canOpen = (f: OutputFile) => f.name.endsWith(".xlsx") && Office.context.requirements.isSetSupported("ExcelApi", "1.8");
  return (
    <div className={s.section}>
      {files.length > 1 && (
        <div>
          <Button appearance="primary" onClick={() => save(zipFiles(files, zipName))}>
            {t("splitSheet.downloadZip")}
          </Button>
        </div>
      )}
      <div className={s.list}>
        {files.map((f) => (
          <div key={f.name} className={fs.file}>
            <Text size={200} className={fs.name} title={f.name}>
              {f.name}
            </Text>
            <Button size="small" appearance="subtle" onClick={() => save(f)}>
              {t("splitSheet.download")}
            </Button>
            {canOpen(f) && (
              <Button size="small" appearance="subtle" onClick={() => void openAsWorkbook(f).catch(onError)}>
                {t("splitSheet.open")}
              </Button>
            )}
          </div>
        ))}
      </div>
      {files.some(canOpen) && <Text size={200}>{t("splitSheet.downloadHint")}</Text>}
    </div>
  );
}

function doneText(done: string, losses: Losses): string {
  return [done, losses.formulas > 0 && t("splitSheet.lostFormulas", { count: losses.formulas }), losses.rules > 0 && t("splitSheet.lostRules", { count: losses.rules })]
    .filter(Boolean)
    .join(" ");
}

export function SplitSheetTool() {
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const [o, setO] = useState<FormState>(() => loadOptions("splitSheet", { ...DEFAULTS, separator: usesDecimalComma() ? ";" : "," }));
  // La scelta di sostituire fogli esistenti si fa ogni volta
  useEffect(() => saveOptions("splitSheet", { ...o, overwrite: false }), [o]);
  const set = (patch: Partial<FormState>) => setO((prev) => ({ ...prev, ...patch }));

  const [lines, setLines] = useState<string[]>([]);
  const [key, setKey] = useState(0);
  const [groups, setGroups] = useState<ValueGroup[]>([]);
  const [excluded, setExcluded] = useState<ReadonlySet<string>>(new Set());
  const [progress, setProgress] = useState("");
  const [created, setCreated] = useState<string[]>([]);
  const [files, setFiles] = useState<{ files: OutputFile[]; zipName: string } | null>(null);

  const { target } = range;
  const { axis, headers } = o;
  const byValue = o.by === "value";

  // Con un altro intervallo o un altro verso la colonna scelta non ha più senso
  useEffect(() => setKey(0), [target, axis]);

  useEffect(() => {
    let alive = true;
    (target ? listLines(target, axis, headers) : Promise.resolve([])).catch(() => []).then((x) => alive && setLines(x));
    return () => {
      alive = false;
    };
  }, [target, axis, headers]);

  useEffect(() => {
    let alive = true;
    const inRange = target && key < (axis === "rows" ? target.cols : target.rows);
    setGroups([]);
    setExcluded(new Set());
    (byValue && inRange ? listGroups(target, { axis, headers, key }) : Promise.resolve([])).catch(() => []).then((x) => alive && setGroups(x));
    return () => {
      alive = false;
    };
  }, [target, axis, headers, key, byValue]);

  const selected = groups.filter((g) => !excluded.has(g.key));

  const options = { ...o, key, selected: excluded.size ? selected.map((g) => g.key) : undefined };
  // Con un'altra colonna i gruppi arrivano dopo un attimo: prima non si sa che cosa creare
  const live = useLive(async () => (target && (!byValue || selected.length) ? previewPieces(target, options) : null), [target, axis, headers, o.by, o.step, o.output, o.format, o.prefix, o.overwrite, key, groups, excluded]);
  const preview = useMemo(
    () => live.value && buildListPreview([t(`splitSheet.preview.${o.output}`), t(`rearrange.${axis}`)], live.value.map((p) => [p.name, String(p.lines)])),
    [live.value],
  );
  const tooMany = o.output === "sheets" && !!live.value && live.value.length > MAX_SHEETS;

  const onRun = () =>
    runner.run(async () => {
      if (!target) return { kind: "error", text: t("common.noRange") };
      setCreated([]);
      setFiles(null);
      setProgress("");
      if (o.output === "sheets") {
        const { ids, losses } = await splitToSheets(target, options, setProgress);
        setCreated(ids);
        live.refresh();
        return { kind: "success", text: doneText(t("splitSheet.done.sheets", { count: ids.length }), losses) };
      }
      const { files: made, losses } = await splitToFiles(target, options, setProgress);
      setFiles({ files: made, zipName: o.prefix + target.sheet });
      return { kind: "success", text: doneText(t("splitSheet.done.files", { count: made.length }), losses) };
    });

  const onDelete = () =>
    runner.run(async () => {
      setProgress("");
      await deleteSheets(created);
      setCreated([]);
      live.refresh();
      return { kind: "info", text: t("splitSheet.deleted", { count: created.length }) };
    });

  const onOpenError = (e: unknown) => runner.setOutcome({ kind: "error", ...explain(e, placeName("splitSheet")) });

  const toggle = (k: string, on: boolean) =>
    setExcluded((prev) => {
      const next = new Set(prev);
      if (on) next.delete(k);
      else next.add(k);
      return next;
    });

  const toSheets = o.output === "sheets";
  const withFormats = toSheets || o.format === "xlsx";

  return (
    <div className={s.form}>
      <Description text={t("splitSheet.description")} />
      <RangeField label={t("splitSheet.range")} state={range} />

      <div className={s.section}>
        <Field label={t("splitSheet.axis")}>
          <RadioGroup layout="horizontal" value={axis} onChange={(_, d) => set({ axis: d.value as SplitAxis })}>
            <Radio value="rows" label={t("splitSheet.axis.rows")} />
            <Radio value="columns" label={t("splitSheet.axis.columns")} />
          </RadioGroup>
        </Field>
        <NumberField label={t(`splitSheet.headers.${axis}`)} value={headers} min={0} max={999} onChange={(v) => set({ headers: v })} />
        <Field label={t("splitSheet.by")}>
          <RadioGroup value={o.by} onChange={(_, d) => set({ by: d.value as FormState["by"] })}>
            <Radio value="value" label={t(`splitSheet.by.value.${axis}`)} />
            <Radio value="step" label={t(`splitSheet.by.step.${axis}`)} />
          </RadioGroup>
        </Field>
        {byValue ? (
          <>
            <Field label={t(`splitSheet.key.${axis}`)}>
              <Select value={String(key)} onChange={(_, d) => setKey(Number(d.value))}>
                {lines.map((name, i) => (
                  <option key={i} value={i}>
                    {name}
                  </option>
                ))}
              </Select>
            </Field>
            <Checkbox label={t(`splitSheet.dropKey.${axis}`)} checked={o.dropKey} onChange={(_, d) => set({ dropKey: !!d.checked })} />
            {groups.length > 0 && (
              <>
                <Text weight="semibold">{t("splitSheet.values")}</Text>
                <Checkbox
                  label={t("splitSheet.allNone")}
                  checked={selected.length === groups.length ? true : selected.length ? "mixed" : false}
                  onChange={(_, d) => setExcluded(new Set(d.checked ? [] : groups.map((g) => g.key)))}
                />
                <div className={s.list}>
                  {groups.slice(0, 1000).map((g) => (
                    <Checkbox
                      key={g.key}
                      label={`${g.label.trim() || t("splitSheet.emptyName")} (${g.lines.length})`}
                      checked={!excluded.has(g.key)}
                      onChange={(_, d) => toggle(g.key, !!d.checked)}
                    />
                  ))}
                </div>
              </>
            )}
          </>
        ) : (
          <NumberField label={t(`splitSheet.step.${axis}`)} value={o.step} min={1} max={1000000} onChange={(v) => set({ step: v })} />
        )}
      </div>

      <div className={s.section}>
        <Field label={t("splitSheet.output")}>
          <RadioGroup value={o.output} onChange={(_, d) => set({ output: d.value as FormState["output"] })}>
            <Radio value="sheets" label={t("splitSheet.output.sheets")} />
            <Radio value="files" label={t("splitSheet.output.files")} />
          </RadioGroup>
        </Field>
        {!toSheets && (
          <>
            <Field label={t("splitSheet.format")}>
              <RadioGroup value={o.format} onChange={(_, d) => set({ format: d.value as FileFormat })}>
                <Radio value="xlsx" label={t("splitSheet.format.xlsx")} />
                <Radio value="csv" label={t("splitSheet.format.csv")} />
              </RadioGroup>
            </Field>
            {o.format === "csv" && (
              <Field label={t("splitSheet.separator")}>
                <Input value={o.separator} maxLength={5} style={{ width: "100px" }} onChange={(_, d) => set({ separator: d.value })} />
              </Field>
            )}
            <Field label={t("splitSheet.prefix")}>
              <Input value={o.prefix} onChange={(_, d) => set({ prefix: d.value })} />
            </Field>
          </>
        )}
        {withFormats && (
          <>
            <Checkbox label={t("splitSheet.keepFormats")} checked={o.keepFormats} onChange={(_, d) => set({ keepFormats: !!d.checked })} />
            <Checkbox label={t("splitSheet.valuesOnly")} checked={o.valuesOnly} onChange={(_, d) => set({ valuesOnly: !!d.checked })} />
            {!o.valuesOnly && <Description text={t(`splitSheet.formulasHint.${o.output}`)} />}
            {toSheets && <Checkbox label={t("splitSheet.pageSetup")} checked={o.pageSetup} onChange={(_, d) => set({ pageSetup: !!d.checked })} />}
            <Checkbox label={t("splitSheet.samePosition")} checked={o.samePosition} onChange={(_, d) => set({ samePosition: !!d.checked })} />
          </>
        )}
        {toSheets && (
          <Field label={t("splitSheet.sameName")}>
            <RadioGroup value={o.overwrite ? "overwrite" : "rename"} onChange={(_, d) => set({ overwrite: d.value === "overwrite" })}>
              <Radio value="rename" label={t("splitSheet.rename")} />
              <Radio value="overwrite" label={t("splitSheet.overwrite")} />
            </RadioGroup>
          </Field>
        )}
      </div>

      <PreviewPanel
        data={null}
        table={preview ?? undefined}
        summary={[t(`splitSheet.count.${o.output}`, { count: live.value?.length ?? 0 })]}
        problem={tooMany ? t("splitSheet.tooManySheets", { count: live.value!.length, max: MAX_SHEETS }) : live.problem}
      />
      <RunBar busy={runner.busy} disabled={!target || (byValue && !selected.length) || (!toSheets && o.format === "csv" && !o.separator)} onRun={onRun} outcome={runner.outcome} progress={progress} />
      {created.length > 0 && !runner.busy && (
        <div>
          <Button size="small" onClick={onDelete}>
            {t("splitSheet.deleteCreated")}
          </Button>
        </div>
      )}
      {files && !runner.busy && <Files {...files} onError={onOpenError} />}
    </div>
  );
}
