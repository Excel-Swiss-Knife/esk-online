/** Ordina i fogli, Mostra i fogli nascosti, Crea fogli da un elenco. */
import { useCallback, useEffect, useMemo, useState } from "react";
import { Button, Checkbox, Field, Radio, RadioGroup, Select, Text } from "@fluentui/react-components";
import { buildListPreview, planNewSheets, planSheetOrder } from "@esk/core";
import { addSheets, listSheets, sheetLabels, showSheets, sortSheets, type SheetInfo } from "../excel/sheetTools";
import { MAX_SHEETS } from "../excel/splitSheet";
import { t } from "../i18n";
import { loadOptions, saveOptions } from "../store";
import { Description, IgnoreHidden, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";
import { PreviewPanel, useLive, usePreviewData } from "./Preview";

const someNames = (names: string[]) => names.slice(0, 10).join(", ") + (names.length > 10 ? "…" : "");

/** Fogli della cartella, letti all'apertura e con `reload`. */
function useSheets() {
  const [sheets, setSheets] = useState<SheetInfo[]>([]);
  const reload = useCallback(() => listSheets().then(setSheets, () => setSheets([])), []);
  useEffect(() => void reload(), [reload]);
  return { sheets, reload };
}

export function SortSheetsTool() {
  const s = useStyles();
  const runner = useRunner();
  const { sheets, reload } = useSheets();
  const [o, setO] = useState(() => loadOptions("sortSheets", { descending: false }));
  useEffect(() => saveOptions("sortSheets", o), [o]);
  const [all, setAll] = useState(true);
  const [ends, setEnds] = useState({ first: "", last: "" });
  const listed = sheets.filter((x) => x.visibility !== "VeryHidden").map((x) => x.name);
  const pick = (name: string, fallback: string) => (listed.includes(name) ? name : fallback);
  const first = pick(ends.first, listed[0] ?? "");
  const last = pick(ends.last, listed[listed.length - 1] ?? "");

  const preview = useMemo(() => {
    if (!sheets.length) return null;
    const names = sheets.map((x) => x.name);
    const veryHidden = new Set(sheets.filter((x) => x.visibility === "VeryHidden").map((x) => x.name));
    const order = planSheetOrder(names, veryHidden, all ? names[0] : first, all ? names[names.length - 1] : last, o.descending);
    if (!order) return null;
    const rows = order.names.filter((n) => !veryHidden.has(n)).map((n) => [n, String(listed.indexOf(n) + 1)]);
    return { moves: order.moves.length, table: buildListPreview([t("splitSheet.preview.sheets"), t("sortSheets.preview.now")], rows) };
  }, [sheets, all, first, last, o]);

  const onRun = () =>
    runner.run(async () => {
      // I fogli possono essere cambiati dopo l'apertura dello strumento
      const now = all ? await listSheets() : [];
      const moved = await (all ? sortSheets(now[0].name, now[now.length - 1].name, o.descending) : sortSheets(first, last, o.descending));
      await reload();
      return moved ? { kind: "success", text: t("sortSheets.done") } : { kind: "info", text: t("sortSheets.already") };
    });

  return (
    <div className={s.form}>
      <Description text={t("sortSheets.description")} />
      <Field label={t("sortSheets.order")}>
        <RadioGroup value={o.descending ? "desc" : "asc"} onChange={(_, d) => setO({ descending: d.value === "desc" })}>
          <Radio value="asc" label={t("uniqueList.sort.asc")} />
          <Radio value="desc" label={t("uniqueList.sort.desc")} />
        </RadioGroup>
      </Field>
      <Checkbox
        label={t("sortSheets.all")}
        checked={all}
        onChange={(_, d) => {
          setAll(!!d.checked);
          void reload();
        }}
      />
      {!all &&
        (["first", "last"] as const).map((end) => (
          <Field key={end} label={t(`sortSheets.${end}`)}>
            <Select value={end === "first" ? first : last} onChange={(_, d) => setEnds({ first, last, [end]: d.value })}>
              {listed.map((name) => (
                <option key={name} value={name}>
                  {name}
                </option>
              ))}
            </Select>
          </Field>
        ))}
      <PreviewPanel data={null} table={preview?.table} summary={[t(preview?.moves ? "sortSheets.preview" : "sortSheets.already")]} />
      <RunBar busy={runner.busy} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}

export function ShowSheetsTool() {
  const s = useStyles();
  const runner = useRunner();
  const { sheets, reload } = useSheets();
  const [o, setO] = useState(() => loadOptions("showSheets", { moveToEnd: false }));
  useEffect(() => saveOptions("showSheets", o), [o]);
  const [excluded, setExcluded] = useState<string[]>([]);
  const hidden = sheets.filter((x) => x.visibility !== "Visible");
  const chosen = hidden.map((x) => x.name).filter((n) => !excluded.includes(n));

  const onRun = () =>
    runner.run(async () => {
      const count = await showSheets(chosen, o.moveToEnd);
      await reload();
      return { kind: "success", text: t("showSheets.done", { count }) };
    });

  return (
    <div className={s.form}>
      <Description text={t("showSheets.description")} />
      {hidden.length ? (
        // Non in un Field, che darebbe lo stesso id a tutte le caselle
        <div className={s.section}>
          <Text weight="semibold">{t("showSheets.list")}</Text>
          <div className={s.list}>
            {hidden.map(({ name, visibility }) => (
              <Checkbox
                key={name}
                label={visibility === "VeryHidden" ? t("showSheets.veryHidden", { name }) : name}
                checked={!excluded.includes(name)}
                onChange={(_, d) => setExcluded((prev) => (d.checked ? prev.filter((n) => n !== name) : [...prev, name]))}
              />
            ))}
          </div>
        </div>
      ) : (
        <Text size={200}>{t("showSheets.none")}</Text>
      )}
      <div>
        <Button size="small" onClick={() => void reload()}>
          {t("showSheets.reload")}
        </Button>
      </div>
      <Checkbox label={t("showSheets.moveToEnd")} checked={o.moveToEnd} onChange={(_, d) => setO({ moveToEnd: !!d.checked })} />
      <RunBar busy={runner.busy} disabled={!chosen.length} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}

export function AddSheetsTool() {
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const [o, setO] = useState(() => loadOptions("addSheets", { ignoreHidden: false }));
  useEffect(() => saveOptions("addSheets", o), [o]);

  const { data, refresh } = usePreviewData(range.target, o);
  const sheets = useLive(listSheets, [range.target]);
  const preview = useMemo(() => {
    if (!data || !sheets.value) return null;
    const plan = planNewSheets(sheetLabels(data.grid), sheets.value.map((x) => x.name));
    return { ...plan, table: buildListPreview([t("splitSheet.preview.sheets")], plan.create.map((n) => [n])) };
  }, [data, sheets.value]);
  const summary: string[] = [];
  if (preview) {
    if (!preview.create.length) summary.push(t("addSheets.none"));
    else if (data?.onlyRows === undefined) summary.push(t("splitSheet.count.sheets", { count: preview.create.length }));
    if (preview.existing.length) summary.push(t("addSheets.existing", { names: someNames(preview.existing) }));
  }

  const onRun = () =>
    runner.run(async () => {
      if (!range.target) return { kind: "error", text: t("common.noRange") };
      const { created, existing } = await addSheets(range.target, o.ignoreHidden);
      refresh();
      sheets.refresh();
      const skipped = existing.length ? ` ${t("addSheets.existing", { names: someNames(existing) })}` : "";
      return created ? { kind: "success", text: t("splitSheet.done.sheets", { count: created }) + skipped } : { kind: "info", text: t("addSheets.none") + skipped };
    });

  return (
    <div className={s.form}>
      <Description text={t("addSheets.description")} />
      <RangeField label={t("addSheets.range")} state={range} />
      <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => setO({ ignoreHidden })} />
      <PreviewPanel
        data={data}
        table={preview?.table}
        summary={summary}
        problem={preview && preview.create.length > MAX_SHEETS ? t("addSheets.tooMany", { count: preview.create.length, max: MAX_SHEETS }) : undefined}
      />
      <RunBar busy={runner.busy} disabled={!range.target} onRun={onRun} outcome={runner.outcome} />
    </div>
  );
}
