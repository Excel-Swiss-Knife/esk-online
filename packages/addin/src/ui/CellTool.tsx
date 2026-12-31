/**
 * Maschera comune degli strumenti che trasformano una cella alla volta: intervallo, intero foglio,
 * celle nascoste, anteprima, esecuzione e memoria delle opzioni. Ogni strumento aggiunge solo le sue opzioni.
 */
import { useEffect, useMemo, useState, type ReactNode } from "react";
import { Button } from "@fluentui/react-components";
import { buildCellsPreview, planCells, type Cell, type CellTransform } from "@esk/core";
import { usedRangeOfActiveSheet, type TargetRange } from "../excel/range";
import { runCells } from "../excel/tools";
import { t } from "../i18n";
import { recorded } from "../recording";
import { loadOptions, saveOptions, type ToolId } from "../store";
import { Description, IgnoreHidden, RangeField, RunBar, useRunner, useStyles, useTargetRange, WholeSheet } from "./common";
import { CellsPreviewPanel, usePreviewData } from "./Preview";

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
  /** Celle lasciate apposta come sono: dopo l'esecuzione si dice quante, con questo testo. */
  kept?: { test: (cell: Cell, o: O) => boolean; text: (count: number) => string };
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

  const { data, refresh } = usePreviewData(range.target, o);
  const preview = useMemo(
    () => (data && !problem ? buildCellsPreview(data.grid, planCells(data.grid, transform, props.includeErrors), data.target) : null),
    [data, transform, problem],
  );

  const onRun = () =>
    runner.run(async () => {
      const target = o.wholeSheet ? await usedRangeOfActiveSheet() : range.target;
      if (!target) return { kind: "error", text: t("common.noRange") };
      let keptCount = 0;
      const counting: CellTransform = (cell) => {
        if (props.kept?.test(cell, o)) keptCount++;
        return transform(cell);
      };
      const n = await recorded({ tool: props.id, options: o, target }, () => runCells(target, counting, o.ignoreHidden, props.includeErrors));
      refresh();
      const kept = keptCount ? ` ${props.kept!.text(keptCount)}` : "";
      return n === 0
        ? { kind: "info", text: t("common.nothingToDo") + kept }
        : { kind: "success", text: `${t("common.cellsChanged", { count: n })} ${t("common.undoHint")}${kept}` };
    });

  return (
    <div className={s.form}>
      <Description text={props.description} />
      <RangeField label={t("common.range")} state={range} disabled={o.wholeSheet} />
      <WholeSheet checked={o.wholeSheet} onChange={(wholeSheet) => set({ wholeSheet } as Partial<O & Common>)} />

      {props.children(o, set as (patch: Partial<O>) => void, range.target)}
      <IgnoreHidden checked={o.ignoreHidden} onChange={(ignoreHidden) => set({ ignoreHidden } as Partial<O & Common>)} />

      <CellsPreviewPanel data={data} preview={preview} problem={problem} />

      <RunBar busy={runner.busy} disabled={!!problem || (!o.wholeSheet && !range.target)} onRun={onRun} outcome={runner.outcome} />
      <div>
        <Button size="small" appearance="subtle" onClick={() => setO(defaults)}>
          {t("common.defaults")}
        </Button>
      </div>
    </div>
  );
}
