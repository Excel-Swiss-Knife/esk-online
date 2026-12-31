/**
 * Azioni immediate del clic destro: lavorano sulle celle selezionate senza aprire il riquadro, come le voci
 * "CTX" di ESK desktop. Le celle nascoste si saltano sempre e le formule non diventano mai valori.
 */
import { caseTransform, textToNumberTransform, type CaseMode, type CellTransform, type TextToNumberOptions } from "@esk/core";
import { t, usesDecimalComma } from "../i18n";
import { recorded } from "../recording";
import { noteRun } from "../reminder";
import { loadOptions, markUsed, setView, type ToolId } from "../store";
import { ToolError } from "./errors";
import { canSkipHidden } from "./grid";
import { rangeFromSelection, type TargetRange } from "./range";
import { runCells, runTrim } from "./tools";

interface QuickAction {
  /** Nome della funzione nel manifest: non va cambiato, i menu installati lo conservano. */
  name: string;
  /** Strumento che fa la stessa cosa con le opzioni. */
  tool: ToolId;
  run: (target: TargetRange) => Promise<number>;
}

export function toNumberDefaults(): TextToNumberOptions {
  const [decimal, thousands] = usesDecimalComma() ? [",", "."] : [".", ","];
  return { direction: "toNumber", decimal, thousands };
}

const changeCase = (mode: CaseMode) => (target: TargetRange) => {
  const o = { mode, afterPunctuation: false, keepFormulas: true };
  return recorded({ tool: "case", options: { ...o, ignoreHidden: true }, target }, () => runCells(target, caseTransform(o), true));
};

/** I separatori sono gli ultimi scelti in "Numeri testuali ↔ numeri". */
const convert = (direction: TextToNumberOptions["direction"]) => (target: TargetRange) => {
  const o = { ...loadOptions("toNumbers", toNumberDefaults()), direction };
  const transform = textToNumberTransform(o);
  const constantsOnly: CellTransform = (cell) => (cell.formula ? undefined : transform(cell));
  return recorded({ tool: "toNumbers", options: { ...o, ignoreHidden: true, constantsOnly: true }, target }, () => runCells(target, constantsOnly, true));
};

const trimAll = (target: TargetRange) => {
  const o = { mode: "all", keepFormulas: true, ignoreHidden: true } as const;
  return recorded({ tool: "trim", options: o, target }, () => runTrim(target, o));
};

export const QUICK_ACTIONS: QuickAction[] = [
  { name: "quickUpper", tool: "case", run: changeCase("upper") },
  { name: "quickLower", tool: "case", run: changeCase("lower") },
  { name: "quickProper", tool: "case", run: changeCase("proper") },
  { name: "quickTrim", tool: "trim", run: trimAll },
  { name: "quickToNumber", tool: "toNumbers", run: convert("toNumber") },
  { name: "quickToText", tool: "toNumbers", run: convert("toText") },
];

/** Esegue l'azione. Se non c'era nulla da fare o qualcosa va storto, apre lo strumento e lo dice lì. */
export async function runQuickAction(action: QuickAction): Promise<void> {
  let notice: string;
  try {
    // Senza sapere quali celle sono nascoste si lascia decidere all'utente nel riquadro
    if (!canSkipHidden()) throw new ToolError("quick.unsupported");
    // Una cella sola resta una cella sola: qui non c'è un'anteprima che mostri l'intervallo allargato
    const target = await rangeFromSelection({ expandSingleCell: false });
    if (target && (await action.run(target)) > 0) {
      markUsed(action.tool);
      noteRun(false);
      return;
    }
    notice = t("quick.nothing");
  } catch (e) {
    notice = e instanceof ToolError ? t(e.key, e.params) : t("common.error", { message: e instanceof Error ? e.message : String(e) });
  }
  setView(action.tool, notice);
  await Office.addin.showAsTaskpane();
}
