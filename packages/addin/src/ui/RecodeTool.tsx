import { useEffect, useRef, useState } from "react";
import { Button, Checkbox, Combobox, Field, Input, Option, Text, makeStyles, tokens } from "@fluentui/react-components";
import { mergeSubsFile, readCell, recodeTransform, serializeSubs, type RecodeOptions, type Substitution } from "@esk/core";
import { loadWholeGrid } from "../excel/grid";
import type { TargetRange } from "../excel/range";
import { t } from "../i18n";
import { CellTool } from "./CellTool";
import { useStyles } from "./common";
import { download, readTextFile, toAnsi } from "./files";

const DEFAULTS: RecodeOptions = { subs: [], wholeCell: true, caseSensitive: false };
/** Oltre questo numero l'elenco a discesa sarebbe inutilizzabile: si può comunque digitare. */
const MAX_VALUES = 300;

const useSubStyles = makeStyles({
  sub: { display: "flex", alignItems: "center", gap: tokens.spacingHorizontalS },
  text: { flexGrow: 1, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "pre" },
});

async function distinctValues(target: TargetRange): Promise<string[]> {
  const grid = await loadWholeGrid(target, false);
  const seen = new Set<string>();
  grid.values.forEach((row, r) =>
    row.forEach((_, c) => {
      if (!grid.errors?.[r][c]) seen.add(readCell(grid, r, c).text);
    }),
  );
  seen.delete("");
  return [...seen].sort((a, b) => a.localeCompare(b, "it", { numeric: true }));
}

function SubsEditor({ subs, target, onChange }: { subs: Substitution[]; target: TargetRange | null; onChange: (s: Substitution[]) => void }) {
  const s = useStyles();
  const ss = useSubStyles();
  const [from, setFrom] = useState("");
  const [to, setTo] = useState("");
  const [note, setNote] = useState("");
  const [values, setValues] = useState<string[]>([]);
  const file = useRef<HTMLInputElement>(null);

  useEffect(() => {
    let alive = true;
    (target ? distinctValues(target) : Promise.resolve([])).catch(() => []).then((v) => alive && setValues(v));
    return () => {
      alive = false;
    };
  }, [target]);

  const add = () => {
    const sub = { from: from || "{null}", to: to || "{null}" };
    const i = subs.findIndex((x) => x.from === sub.from);
    setNote(i < 0 ? "" : t("recode.replaced", { from: sub.from }));
    onChange(i < 0 ? [...subs, sub] : subs.map((x, k) => (k === i ? sub : x)));
    setFrom("");
    setTo("");
  };

  const options = values.filter((v) => !subs.some((x) => x.from === v) && v.toLowerCase().includes(from.toLowerCase())).slice(0, MAX_VALUES);

  const exportFile = () => {
    download("Replace_list.sub", toAnsi(serializeSubs(subs)), "text/plain");
  };

  return (
    <div className={s.section}>
      <Field label={t("recode.from")}>
        <Combobox
          freeform
          value={from}
          selectedOptions={[]}
          onChange={(e) => setFrom(e.target.value)}
          onOptionSelect={(_, d) => setFrom(d.optionValue ?? "")}
        >
          {options.map((v) => (
            <Option key={v} value={v} text={v}>
              {v}
            </Option>
          ))}
        </Combobox>
      </Field>
      <div className={s.row}>
        <Field label={t("recode.to")} className={s.grow}>
          <Input value={to} onChange={(_, d) => setTo(d.value)} onKeyDown={(e) => e.key === "Enter" && (from || to) && add()} />
        </Field>
        <Button disabled={!from && !to} onClick={add}>
          {t("recode.add")}
        </Button>
      </div>
      {note && <Text size={200}>{note}</Text>}

      <Text weight="semibold">{t("recode.list")}</Text>
      <div className={s.list}>
        {subs.map((x) => (
          <div key={x.from} className={ss.sub}>
            <span className={ss.text}>
              {x.from} → {x.to}
            </span>
            <Button size="small" appearance="subtle" aria-label={t("recode.remove")} title={t("recode.remove")} onClick={() => onChange(subs.filter((y) => y !== x))}>
              ✕
            </Button>
          </div>
        ))}
      </div>
      <div className={s.row}>
        <Button size="small" onClick={() => file.current?.click()}>{t("recode.import")}</Button>
        <Button size="small" disabled={!subs.length} onClick={exportFile}>{t("recode.export")}</Button>
        <Button size="small" disabled={!subs.length} onClick={() => onChange([])}>{t("recode.clear")}</Button>
      </div>
      <input
        ref={file}
        type="file"
        accept=".sub,.txt"
        hidden
        onChange={async (e) => {
          const f = e.target.files?.[0];
          e.target.value = "";
          if (!f) return;
          const merged = mergeSubsFile(subs, await readTextFile(f));
          setNote(t("recode.imported", { count: merged.length - subs.length }));
          onChange(merged);
        }}
      />
    </div>
  );
}

export function RecodeTool() {
  return (
    <CellTool
      id="recode"
      description={t("recode.description")}
      defaults={DEFAULTS}
      transform={recodeTransform}
      problem={(o) => (o.subs.length ? undefined : t("recode.empty"))}
    >
      {(o, set, target) => (
        <>
          <SubsEditor subs={o.subs} target={target} onChange={(subs) => set({ subs })} />
          <Checkbox label={t("recode.wholeCell")} checked={o.wholeCell} onChange={(_, d) => set({ wholeCell: !!d.checked })} />
          <Checkbox label={t("recode.caseSensitive")} checked={o.caseSensitive} onChange={(_, d) => set({ caseSensitive: !!d.checked })} />
        </>
      )}
    </CellTool>
  );
}
