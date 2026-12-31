/** Descrizioni dei passaggi di una Ricetta, con le parole delle maschere. */
import { columnText, type RecipeProblem, type RecipeStep } from "@esk/core";
import { t, type TextKey } from "../i18n";

const quote = (s: unknown) => `"${String(s ?? "")}"`;

/** Le opzioni principali in una riga. */
export function describeOptions({ tool, options: o }: RecipeStep): string {
  const chosen = (prefix: string, keys: string[]) =>
    keys
      .filter((k) => o[k])
      .map((k) => t(`${prefix}.${k}` as TextKey))
      .join(", ");
  switch (tool) {
    case "case":
      return t(`case.${o.mode}` as TextKey);
    case "accents":
      return t(`accents.${o.mode}` as TextKey);
    case "extract":
      return t(`extract.${o.mode}` as TextKey);
    case "toNumbers":
      return t(`toNumbers.${o.direction}` as TextKey);
    case "addText":
      return [o.before && `${t("addText.before")}: ${quote(o.before)}`, o.after && `${t("addText.after")}: ${quote(o.after)}`, o.middle !== "none" && quote(o.middleText)].filter(Boolean).join(", ");
    case "replaceChars": {
      const count = t("replaceChars.chars", { count: (o.codes as number[] | undefined)?.length ?? 0 });
      return `${count} ${o.action === "replace" ? `→ ${quote(o.replacement)}` : `(${t("replaceChars.delete").toLowerCase()})`}`;
    }
    case "recode":
      return t("recipe.step.subs", { count: (o.subs as unknown[] | undefined)?.length ?? 0 });
    case "zeros":
      return `${t("zeros.digits")}: ${o.digits}`;
    case "round":
      return `${t(`round.${o.mode}` as TextKey)}, ${t("round.decimals")}: ${o.decimals}`;
    case "ifError":
      return `${t("ifError.value")}: ${quote(o.value)}`;
    case "replaceResult":
      return `${quote(o.result)} → ${quote(o.value)}`;
    case "trim":
      return o.mode === "all" ? t("trim.all") : chosen("trim", ["leading", "trailing", "inside"]);
    case "split":
      return `${t("split.delimiters")}: ${((o.delimiters as string[] | undefined) ?? []).join("  ")}`;
    case "joinColumns":
      return `${t("join.delimiter")}: ${quote(o.delimiter)}`;
    case "duplicates":
      return t(`dup.action.${o.action}` as TextKey);
    case "deleteLines":
      return [
        chosen("deleteLines", ["emptyRows", "emptyCols"]),
        o.useFirstRows && `${t("deleteLines.firstRows")}: ${o.firstRows}`,
        o.useFirstCols && `${t("deleteLines.firstCols")}: ${o.firstCols}`,
      ]
        .filter(Boolean)
        .join(", ");
    case "fill":
      return `${t(`fill.action.${o.action}` as TextKey)}, ${t(`fill.direction.${o.direction}` as TextKey).toLowerCase()}`;
    case "emptyCells":
      return chosen("emptyCells", ["ghost", "spaces", "nonPrintable", "nullFormulas"]);
    default:
      return "";
  }
}

/** Su quali colonne lavora. */
export function describePlace(step: RecipeStep): string {
  const refs = step.columns ?? step.keys;
  return refs ? t("recipe.step.columns", { names: refs.map(columnText).join("; ") }) : t("recipe.step.table");
}

export function problemText(p: RecipeProblem, tool: string): string {
  const what =
    p.kind === "missing" ? t("recipe.problem.missing", { name: columnText(p.ref) }) : p.kind === "obstacle" ? t(`recipe.obstacle.${p.obstacle}`) : p.kind === "tooLong" ? t("join.tooLong") : p.kind === "fewColumns" ? t("join.min.columns") : t(`recipe.problem.${p.kind}`);
  return `${t("recipe.problem.step", { step: p.step + 1, tool })} ${what}`;
}
