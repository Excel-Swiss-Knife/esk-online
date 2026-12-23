/** Formattazione condizionale: dalle regole lette con Office.js al formato dei file .xlsx. */
import { rectText } from "./address";
import { formulaString } from "./cells";
import { moveFormula, moveRects, type MoveContext } from "./moveFormula";
import type { Rect } from "./region";

/** Formato applicato da una regola. */
export interface RuleStyle {
  fill?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  underline?: "single" | "double";
}

/** Soglia di scale di colori, barre e icone. I nomi sono quelli di Office.js. */
export interface Threshold {
  type: string;
  formula?: string;
}

export type RuleDetail =
  | { kind: "cellValue"; operator: string; formula1: string; formula2?: string }
  | { kind: "custom"; formula: string }
  | { kind: "text"; operator: string; text: string }
  | { kind: "topBottom"; type: string; rank: number }
  | { kind: "preset"; criterion: string }
  | { kind: "colorScale"; points: (Threshold & { color: string })[] }
  | { kind: "dataBar"; lower: Threshold; upper: Threshold; color: string; barOnly: boolean }
  | { kind: "iconSet"; style: string; criteria: (Threshold & { operator: string })[]; reverse: boolean; iconOnly: boolean };

export interface ConditionalRule {
  /** Zone del foglio di partenza. */
  areas: Rect[];
  stopIfTrue: boolean;
  style?: RuleStyle;
  detail: RuleDetail;
}

/** Regola pronta per il file; la priorità è la posizione nell'elenco. */
export interface XlsxRule {
  areas: Rect[];
  stopIfTrue: boolean;
  style?: RuleStyle;
  /** Attributi e contenuto di <cfRule>, con i testi ancora da codificare per XML. */
  attributes: Record<string, string>;
  formulas: string[];
  scale?: { tag: "colorScale" | "dataBar" | "iconSet"; attributes: Record<string, string>; points: { type: string; val?: string; gte?: boolean }[]; colors: string[] };
}

const OPERATORS: Record<string, string> = {
  Between: "between",
  NotBetween: "notBetween",
  EqualTo: "equal",
  NotEqualTo: "notEqual",
  GreaterThan: "greaterThan",
  LessThan: "lessThan",
  GreaterThanOrEqual: "greaterThanOrEqual",
  LessThanOrEqual: "lessThanOrEqual",
};

/** Per ogni criterio predefinito: attributi e formula, dove @ è la prima cella della zona. */
const PRESETS: Record<string, [Record<string, string>, string?]> = {
  Blanks: [{ type: "containsBlanks" }, "LEN(TRIM(@))=0"],
  NonBlanks: [{ type: "notContainsBlanks" }, "LEN(TRIM(@))>0"],
  Errors: [{ type: "containsErrors" }, "ISERROR(@)"],
  NonErrors: [{ type: "notContainsErrors" }, "NOT(ISERROR(@))"],
  UniqueValues: [{ type: "uniqueValues" }],
  DuplicateValues: [{ type: "duplicateValues" }],
  Yesterday: [{ type: "timePeriod", timePeriod: "yesterday" }, "FLOOR(@,1)=TODAY()-1"],
  Today: [{ type: "timePeriod", timePeriod: "today" }, "FLOOR(@,1)=TODAY()"],
  Tomorrow: [{ type: "timePeriod", timePeriod: "tomorrow" }, "FLOOR(@,1)=TODAY()+1"],
  LastSevenDays: [{ type: "timePeriod", timePeriod: "last7Days" }, "AND(TODAY()-FLOOR(@,1)<=6,FLOOR(@,1)<=TODAY())"],
  LastWeek: [{ type: "timePeriod", timePeriod: "lastWeek" }, "AND(TODAY()-ROUNDDOWN(@,0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(@,0)<(WEEKDAY(TODAY())+7))"],
  ThisWeek: [{ type: "timePeriod", timePeriod: "thisWeek" }, "AND(TODAY()-ROUNDDOWN(@,0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(@,0)-TODAY()<=7-WEEKDAY(TODAY()))"],
  NextWeek: [{ type: "timePeriod", timePeriod: "nextWeek" }, "AND(ROUNDDOWN(@,0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(@,0)-TODAY()<=(14-WEEKDAY(TODAY())))"],
  LastMonth: [{ type: "timePeriod", timePeriod: "lastMonth" }, "AND(MONTH(@)=MONTH(EDATE(TODAY(),0-1)),YEAR(@)=YEAR(EDATE(TODAY(),0-1)))"],
  ThisMonth: [{ type: "timePeriod", timePeriod: "thisMonth" }, "AND(MONTH(@)=MONTH(TODAY()),YEAR(@)=YEAR(TODAY()))"],
  NextMonth: [{ type: "timePeriod", timePeriod: "nextMonth" }, "AND(MONTH(@)=MONTH(EDATE(TODAY(),0+1)),YEAR(@)=YEAR(EDATE(TODAY(),0+1)))"],
  AboveAverage: [{ type: "aboveAverage" }],
  BelowAverage: [{ type: "aboveAverage", aboveAverage: "0" }],
  EqualOrAboveAverage: [{ type: "aboveAverage", equalAverage: "1" }],
  EqualOrBelowAverage: [{ type: "aboveAverage", aboveAverage: "0", equalAverage: "1" }],
};
["One", "Two", "Three"].forEach((n, i) => {
  PRESETS[`${n}StdDevAboveAverage`] = [{ type: "aboveAverage", stdDev: String(i + 1) }];
  PRESETS[`${n}StdDevBelowAverage`] = [{ type: "aboveAverage", aboveAverage: "0", stdDev: String(i + 1) }];
});

/** Set di icone esistenti nel formato base; stelle, triangoli e riquadri richiedono un'estensione. */
const ICONS: Record<string, string> = {
  ThreeArrows: "3Arrows",
  ThreeArrowsGray: "3ArrowsGray",
  ThreeFlags: "3Flags",
  ThreeTrafficLights1: "3TrafficLights1",
  ThreeTrafficLights2: "3TrafficLights2",
  ThreeSigns: "3Signs",
  ThreeSymbols: "3Symbols",
  ThreeSymbols2: "3Symbols2",
  FourArrows: "4Arrows",
  FourArrowsGray: "4ArrowsGray",
  FourRedToBlack: "4RedToBlack",
  FourRating: "4Rating",
  FourTrafficLights: "4TrafficLights",
  FiveArrows: "5Arrows",
  FiveArrowsGray: "5ArrowsGray",
  FiveRating: "5Rating",
  FiveQuarters: "5Quarters",
};

/** Regola per una parte: undefined se nella parte non ci sono celle interessate, null se non si può trasferire. */
export function moveRule(rule: ConditionalRule, ctx: MoveContext): XlsxRule | null | undefined {
  const areas = moveRects(rule.areas, ctx);
  if (!areas.length) return undefined;
  // Le formule si riferiscono all'angolo in alto a sinistra dell'insieme delle zone
  const corner = (rs: Rect[]) => ({ row: Math.min(...rs.map((r) => r.row)), col: Math.min(...rs.map((r) => r.col)) });
  const writtenFor = corner(rule.areas);
  const to = corner(areas);
  const cell = { row: ctx.rows[to.row - ctx.origin.row], col: ctx.cols[to.col - ctx.origin.col] };
  const first = rectText({ ...to, rows: 1, cols: 1 });
  const move = (f: string) => moveFormula(f, cell, { ...ctx, output: "file" }, { shared: true, writtenFor })?.slice(1);

  const base = { areas, stopIfTrue: rule.stopIfTrue, style: rule.style };
  const d = rule.detail;
  switch (d.kind) {
    case "cellValue": {
      const operator = OPERATORS[d.operator];
      const formulas = (/etween$/.test(d.operator) ? [d.formula1, d.formula2 ?? ""] : [d.formula1]).map(move);
      return operator && formulas.every(Boolean) ? { ...base, attributes: { type: "cellIs", operator }, formulas: formulas as string[] } : null;
    }
    case "custom": {
      const f = move(d.formula);
      return f ? { ...base, attributes: { type: "expression" }, formulas: [f] } : null;
    }
    case "text": {
      if (d.text.startsWith("=")) return null;
      const q = formulaString(d.text);
      const found: Record<string, [string, string, string]> = {
        Contains: ["containsText", "containsText", `NOT(ISERROR(SEARCH(${q},${first})))`],
        NotContains: ["notContainsText", "notContains", `ISERROR(SEARCH(${q},${first}))`],
        BeginsWith: ["beginsWith", "beginsWith", `LEFT(${first},LEN(${q}))=${q}`],
        EndsWith: ["endsWith", "endsWith", `RIGHT(${first},LEN(${q}))=${q}`],
      };
      const x = found[d.operator];
      return x ? { ...base, attributes: { type: x[0], operator: x[1], text: d.text }, formulas: [x[2]] } : null;
    }
    case "topBottom":
      if (!/^(Top|Bottom)(Items|Percent)$/.test(d.type)) return null;
      return {
        ...base,
        attributes: { type: "top10", rank: String(d.rank), ...(d.type.endsWith("Percent") && { percent: "1" }), ...(d.type.startsWith("Bottom") && { bottom: "1" }) },
        formulas: [],
      };
    case "preset": {
      const p = PRESETS[d.criterion];
      return p ? { ...base, attributes: p[0], formulas: p[1] ? [p[1].replaceAll("@", first)] : [] } : null;
    }
  }

  const point = (p: Threshold, automatic: "min" | "max") => {
    if (p.type === "LowestValue") return { type: "min" };
    if (p.type === "HighestValue") return { type: "max" };
    if (p.type === "Automatic") return { type: automatic };
    const type = { Number: "num", Percent: "percent", Percentile: "percentile", Formula: "formula" }[p.type];
    const val = p.formula === undefined || p.formula === "" ? undefined : move(String(p.formula));
    return type && val ? { type, val } : null;
  };
  const complete = <T>(xs: (T | null)[]): xs is T[] => xs.every((x) => x !== null);
  // Le regole con barre, scale e icone non hanno "interrompi se vera" né un formato
  const plain = { areas, stopIfTrue: false, formulas: [] };
  if (d.kind === "colorScale") {
    const points = d.points.map((p, i) => point(p, i === 0 ? "min" : "max"));
    return complete(points) ? { ...plain, attributes: { type: "colorScale" }, scale: { tag: "colorScale", attributes: {}, points, colors: d.points.map((p) => p.color) } } : null;
  }
  if (d.kind === "dataBar") {
    const points = [point(d.lower, "min"), point(d.upper, "max")];
    return complete(points)
      ? { ...plain, attributes: { type: "dataBar" }, scale: { tag: "dataBar", attributes: d.barOnly ? { showValue: "0" } : {}, points, colors: [d.color] } }
      : null;
  }
  const iconSet = ICONS[d.style];
  // La prima icona non ha soglia: per convenzione è 0%
  const points = d.criteria.map((c, i) => {
    const p = i === 0 ? { type: "percent", val: "0" } : point(c, "min");
    return p && { ...p, gte: i === 0 || c.operator !== "GreaterThan" };
  });
  if (!iconSet || points.length !== Number(iconSet[0]) || !complete(points)) return null;
  return {
    ...plain,
    attributes: { type: "iconSet" },
    scale: { tag: "iconSet", attributes: { iconSet, ...(d.iconOnly && { showValue: "0" }), ...(d.reverse && { reverse: "1" }) }, points, colors: [] },
  };
}
