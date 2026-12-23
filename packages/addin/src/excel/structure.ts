/** Ciò che sta attorno ai valori di un intervallo: tabelle, celle unite e formattazione condizionale. */
import { intersect, type ConditionalRule, type Rect, type RuleDetail, type RuleStyle, type SourceTable, type Threshold, type XlsxTable } from "@esk/core";
import { getRange, type TargetRange } from "./range";

const RECT = "rowIndex,columnIndex,rowCount,columnCount";
const toRect = (r: Excel.Range): Rect => ({ row: r.rowIndex, col: r.columnIndex, rows: r.rowCount, cols: r.columnCount });

export interface SheetTable extends SourceTable {
  area: Rect;
  look: XlsxTable;
}

/** Tabelle del foglio che toccano l'intervallo. */
export async function readTables(ctx: Excel.RequestContext, target: TargetRange): Promise<SheetTable[]> {
  const tables = ctx.workbook.worksheets.getItem(target.sheet).tables;
  tables.load(
    "items/name,items/style,items/showHeaders,items/showTotals,items/highlightFirstColumn,items/highlightLastColumn,items/showBandedRows,items/showBandedColumns,items/showFilterButton",
  );
  await ctx.sync();
  const found = tables.items.map((table) => {
    const range = table.getRange();
    range.load(RECT);
    table.columns.load("items/name");
    return { table, range };
  });
  await ctx.sync();
  return found
    .map(({ table: x, range }) => {
      const area = toRect(range);
      const top = x.showHeaders ? 1 : 0;
      const bottom = x.showTotals ? 1 : 0;
      return {
        name: x.name,
        area,
        data: { ...area, row: area.row + top, rows: area.rows - top - bottom },
        headerRow: x.showHeaders ? area.row : undefined,
        totalRow: x.showTotals ? area.row + area.rows - 1 : undefined,
        columns: x.columns.items.map((c) => c.name),
        look: {
          name: x.name,
          style: x.style,
          firstColumn: x.highlightFirstColumn,
          lastColumn: x.highlightLastColumn,
          bandedRows: x.showBandedRows,
          bandedColumns: x.showBandedColumns,
          filterButton: x.showFilterButton,
        },
      };
    })
    .filter((x) => intersect(x.area, target));
}

/** Celle unite dell'intervallo. Dove Excel non le sa elencare (prima di ExcelApi 1.13) l'elenco è vuoto. */
export async function readMerges(ctx: Excel.RequestContext, target: TargetRange): Promise<Rect[]> {
  if (!Office.context.requirements.isSetSupported("ExcelApi", "1.13")) return [];
  const merged = getRange(ctx, target).getMergedAreasOrNullObject();
  await ctx.sync();
  if (merged.isNullObject) return [];
  merged.areas.load(RECT.split(",").map((p) => `items/${p}`).join(","));
  await ctx.sync();
  return merged.areas.items.map(toRect).flatMap((r) => intersect(r, target) ?? []);
}

const color = (c: string | undefined) => (c && /^#[0-9a-f]{6}$/i.test(c) ? c : undefined);

function ruleStyle(f: Excel.ConditionalRangeFormat): RuleStyle {
  const underline = ({ Single: "single", Double: "double" } as const)[f.font.underline as "Single" | "Double"];
  return {
    fill: color(f.fill.color),
    color: color(f.font.color),
    bold: f.font.bold || undefined,
    italic: f.font.italic || undefined,
    strike: f.font.strikethrough || undefined,
    underline,
  };
}

function loadFormat(f: Excel.ConditionalRangeFormat): Excel.ConditionalRangeFormat {
  f.font.load("bold,italic,color,strikethrough,underline");
  f.fill.load("color");
  return f;
}

/** Mette in coda la lettura di una regola; la funzione restituita la traduce dopo la sincronizzazione. */
function loadRule(cf: Excel.ConditionalFormat): (() => { style?: RuleStyle; detail: RuleDetail }) | null {
  const threshold = (x: { type: string; formula?: string }): Threshold => ({ type: x.type, formula: x.formula === undefined || x.formula === null ? undefined : String(x.formula) });
  switch (cf.type) {
    case "CellValue": {
      const x = cf.cellValue;
      x.load("rule");
      const f = loadFormat(x.format);
      return () => ({ style: ruleStyle(f), detail: { kind: "cellValue", operator: x.rule.operator, formula1: String(x.rule.formula1), formula2: x.rule.formula2 === undefined ? undefined : String(x.rule.formula2) } });
    }
    case "Custom": {
      const x = cf.custom;
      x.rule.load("formula");
      const f = loadFormat(x.format);
      return () => ({ style: ruleStyle(f), detail: { kind: "custom", formula: x.rule.formula } });
    }
    case "ContainsText": {
      const x = cf.textComparison;
      x.load("rule");
      const f = loadFormat(x.format);
      return () => ({ style: ruleStyle(f), detail: { kind: "text", operator: x.rule.operator, text: x.rule.text } });
    }
    case "TopBottom": {
      const x = cf.topBottom;
      x.load("rule");
      const f = loadFormat(x.format);
      return () => ({ style: ruleStyle(f), detail: { kind: "topBottom", type: x.rule.type, rank: x.rule.rank } });
    }
    case "PresetCriteria": {
      const x = cf.preset;
      x.load("rule");
      const f = loadFormat(x.format);
      return () => ({ style: ruleStyle(f), detail: { kind: "preset", criterion: x.rule.criterion } });
    }
    case "ColorScale": {
      const x = cf.colorScale;
      x.load("criteria");
      return () => {
        const { minimum, midpoint, maximum } = x.criteria;
        const points = [minimum, midpoint, maximum].flatMap((p) => (p?.color ? [{ ...threshold(p), color: p.color }] : []));
        return { detail: { kind: "colorScale", points } };
      };
    }
    case "DataBar": {
      const x = cf.dataBar;
      x.load("lowerBoundRule,upperBoundRule,showDataBarOnly");
      x.positiveFormat.load("fillColor");
      return () => ({
        detail: { kind: "dataBar", lower: threshold(x.lowerBoundRule), upper: threshold(x.upperBoundRule), color: color(x.positiveFormat.fillColor) ?? "#638EC6", barOnly: x.showDataBarOnly },
      });
    }
    case "IconSet": {
      const x = cf.iconSet;
      x.load("criteria,style,reverseIconOrder,showIconOnly");
      return () => ({
        detail: { kind: "iconSet", style: x.style, criteria: x.criteria.map((c) => ({ ...threshold(c), operator: c.operator })), reverse: x.reverseIconOrder, iconOnly: x.showIconOnly },
      });
    }
    default:
      return null;
  }
}

/** Regole di formattazione condizionale dell'intervallo, in ordine di priorità, e quante non si sono potute leggere. */
export async function readRules(ctx: Excel.RequestContext, target: TargetRange): Promise<{ rules: ConditionalRule[]; unread: number }> {
  const formats = getRange(ctx, target).conditionalFormats;
  formats.load("items/type,items/priority,items/stopIfTrue");
  await ctx.sync();
  const rules: ConditionalRule[] = [];
  let unread = 0;
  // Una regola alla volta: se Excel non sa leggerne una, le altre restano
  for (const cf of [...formats.items].sort((a, b) => a.priority - b.priority)) {
    try {
      const read = loadRule(cf);
      const { areas } = cf.getRanges();
      areas.load(RECT.split(",").map((p) => `items/${p}`).join(","));
      await ctx.sync();
      if (read) rules.push({ areas: areas.items.map(toRect), stopIfTrue: !!cf.stopIfTrue, ...read() });
      else unread++;
    } catch {
      unread++;
    }
  }
  return { rules, unread };
}
