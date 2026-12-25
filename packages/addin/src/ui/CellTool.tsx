/**
 * Maschera comune degli strumenti che trasformano una cella alla volta: intervallo, intero foglio,
 * celle nascoste, anteprima, esecuzione e memoria delle opzioni. Ogni strumento aggiunge solo le sue opzioni.
 */
import { useEffect, useMemo, useState, type ReactNode } from "react";
import { Button, Checkbox, Text, makeStyles, tokens } from "@fluentui/react-components";
import { planCells, type CellTransform, type Grid } from "@esk/core";
import { loadPreview } from "../excel/grid";
import { usedRangeOfActiveSheet, type TargetRange } from "../excel/range";
import { runCells } from "../excel/tools";
import { t } from "../i18n";
import { loadOptions, saveOptions, type ToolId } from "../store";
import { Description, IgnoreHidden, RangeField, RunBar, useRunner, useStyles, useTargetRange } from "./common";

const usePreviewStyles = makeStyles({
  table: { width: "100%", borderCollapse: "collapse", tableLayout: "fixed", fontSize: tokens.fontSizeBase200 },
  cell: {
    textAlign: "left",
    padding: "2px 4px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "pre",
  },
});

function Preview({ grid, transform, includeErrors }: { grid: Grid | null; transform: CellTransform; includeErrors?: boolean }) {
  const s = usePreviewStyles();
  const changes = useMemo(() => (grid ? planCells(grid, transform, includeErrors).slice(0, 5) : []), [grid, transform]);
  if (!grid) return null;
  if (!changes.length) return <Text size={200}>{t("common.previewNone")}</Text>;
  return (
    <table className={s.table}>
      <thead>
        <tr>
          <th className={s.cell}>{t("common.before")}</th>
          <th className={s.cell}>{t("common.after")}</th>
        </tr>
      </thead>
      <tbody>
        {changes.map((c) => (
          <tr key={`${c.row}:${c.col}`}>
            <td className={s.cell} title={c.before}>{c.before}</td>
            <td className={s.cell} title={c.after}>{c.after}</td>
          </tr>
        ))}
      </tbody>
    </table>
  );
}

interface Common {
  wholeSheet: boolean;
  ignoreHidden: boolean;
}

export interface CellToolProps<O extends object> {
  id: ToolId;
  description: string;
  defaults: O;
  transform: (o: O) => CellTransform;
  /** Messaggio se le opzioni non permettono di eseguire. */
  problem?: (o: O) => string | undefined;
  /** Elabora anche le celle con errori, che di norma si saltano. */
  includeErrors?: boolean;
  children: (o: O, set: (patch: Partial<O>) => void, target: TargetRange | null) => ReactNode;
}

export function CellTool<O extends object>(props: CellToolProps<O>) {
  const s = useStyles();
  const range = useTargetRange();
  const runner = useRunner();
  const defaults = { ...props.defaults, wholeSheet: false, ignoreHidden: false } as O & Common;
  const [o, setO] = useState<O & Common>(() => loadOptions(props.id, defaults));
  useEffect(() => saveOptions(props.id, o), [o]);
  const set = (patch: Partial<O & Common>) => setO((prev) => ({ ...prev, ...patch }));

  const problem = props.problem?.(o);
  const transform = useMemo(() => props.transform(o), [o]);

  const [grid, setGrid] = useState<Grid | null>(null);
  const [runs, setRuns] = useState(0);
  useEffect(() => {
    let alive = true;
    const load = async () => {
      const target = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      return target ? loadPreview(target, o.ignoreHidden) : null;
    };
    load()
      .catch(() => null)
      .then((g) => alive && setGrid(g));
    return () => {
      alive = false;
    };
  }, [range.target, o.wholeSheet, o.ignoreHidden, runs]);

  const onRun = () =>
    runner.run(async () => {
      const target = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!target) return { kind: "error", text: t("common.noRange") };
      const n = await runCells(target, transform, o.ignoreHidden, props.includeErrors);
      setRuns((x) => x + 1);
      return n === 0
        ? { kind: "info", text: t("common.nothingToDo") }
        : { kind: "success", text: `${t("common.cellsChanged", { count: n })} ${t("common.undoHint")}` };
    });

  return (
    <div className={s.form}>
      <Description text={props.description} />
      <RangeField label={t("common.range")} state={range} disabled={o.wholeSheet} />
      <Checkbox label={t("common.wholeSheet")} checked={o.wholeSheet} onChange={(_, d) => set({ wholeSheet: !!d.checked } as Partial<O & Common>)} />

      {props.children(o, set as (patch: Partial<O>) => void, range.target)}
      <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => set({ ignoreHidden } as Partial<O & Common>)} />

      <div className={s.section}>
        <Text weight="semibold">{t("common.preview")}</Text>
        {problem ? <Text size={200}>{problem}</Text> : <Preview grid={grid} transform={transform} includeErrors={props.includeErrors} />}
      </div>

      <RunBar busy={runner.busy} disabled={!!problem || (!o.wholeSheet && !range.target)} onRun={onRun} outcome={runner.outcome} />
      <div>
        <Button size="small" appearance="subtle" onClick={() => setO(defaults)}>
          {t("common.defaults")}
        </Button>
      </div>
    </div>
  );
}
