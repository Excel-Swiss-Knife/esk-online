/** Lettura dei formati delle celle con Office.js, tradotti per i file .xlsx (CellStyle). */
import type { BorderSide, CellStyle, Grid } from "@esk/core";
import { getRange, type TargetRange } from "./range";

/** Celle per richiesta: i formati di una cella occupano circa 700 byte, il limite su Excel web è ~5 MB. */
const CELLS_PER_READ = 4000;

const UNDERLINE: Record<string, string> = { Single: "single", Double: "double", SingleAccountant: "singleAccounting", DoubleAccountant: "doubleAccounting" };
const HORIZONTAL: Record<string, string> = {
  Left: "left",
  Center: "center",
  Right: "right",
  Fill: "fill",
  Justify: "justify",
  CenterAcrossSelection: "centerContinuous",
  Distributed: "distributed",
};
/** "Bottom" è il valore predefinito e non si scrive. */
const VERTICAL: Record<string, string> = { Top: "top", Center: "center", Justify: "justify", Distributed: "distributed" };

function borderSide(b?: Excel.CellBorder): BorderSide | undefined {
  if (!b?.style || b.style === "None") return undefined;
  const heavy = b.weight === "Medium" || b.weight === "Thick";
  const style = {
    Continuous: b.weight === "Hairline" ? "hair" : b.weight === "Medium" ? "medium" : b.weight === "Thick" ? "thick" : "thin",
    Dash: heavy ? "mediumDashed" : "dashed",
    DashDot: heavy ? "mediumDashDot" : "dashDot",
    DashDotDot: heavy ? "mediumDashDotDot" : "dashDotDot",
    Dot: "dotted",
    Double: "double",
    SlantDashDot: "slantDashDot",
  }[b.style];
  return { style: style ?? "thin", color: hex(b.color) };
}

const hex = (c: string | undefined) => (c && /^#[0-9a-f]{6}$/i.test(c) ? c : undefined);

/** Orientamento di Office.js (-90…90, 180 = verticale) → SpreadsheetML (0…180, 255 = verticale). */
function rotation(o: number | undefined): number | undefined {
  if (!o) return undefined;
  if (o === 180) return 255;
  return o < 0 ? 90 - o : o;
}

function toStyle(f: Excel.CellPropertiesFormat | undefined, numberFormat: string): CellStyle {
  const style: CellStyle = { numberFormat };
  if (!f) return style;
  const { font, borders } = f;
  if (font) {
    style.font = {
      name: font.name,
      size: font.size,
      color: hex(font.color),
      bold: font.bold,
      italic: font.italic,
      strike: font.strikethrough,
      underline: UNDERLINE[font.underline ?? ""],
    };
  }
  // Excel restituisce bianco anche per "nessun riempimento": scriverlo nasconderebbe la griglia
  const fill = hex(f.fill?.color);
  if (fill && fill.toUpperCase() !== "#FFFFFF") style.fill = fill;
  const sides = { left: borderSide(borders?.left), right: borderSide(borders?.right), top: borderSide(borders?.top), bottom: borderSide(borders?.bottom) };
  if (Object.values(sides).some(Boolean)) style.border = sides;
  const alignment = {
    horizontal: HORIZONTAL[f.horizontalAlignment ?? ""],
    vertical: VERTICAL[f.verticalAlignment ?? ""],
    wrapText: f.wrapText || undefined,
    indent: f.indentLevel || undefined,
    textRotation: rotation(f.textOrientation),
  };
  if (Object.values(alignment).some(Boolean)) style.alignment = alignment;
  return style;
}

export async function cellStyles(ctx: Excel.RequestContext, target: TargetRange, grid: Grid, progress: (percent: number) => void): Promise<CellStyle[][]> {
  const out: CellStyle[][] = [];
  // Le celle con lo stesso formato condividono lo stesso oggetto: meno memoria e file più rapidi da scrivere
  const seen = new Map<string, CellStyle>();
  const step = Math.max(1, Math.floor(CELLS_PER_READ / target.cols));
  for (let start = 0; start < target.rows; start += step) {
    progress(Math.round((start / target.rows) * 100));
    const part = getRange(ctx, { ...target, row: target.row + start, rows: Math.min(step, target.rows - start) }).getCellProperties({
      format: {
        fill: { color: true },
        font: { name: true, size: true, color: true, bold: true, italic: true, strikethrough: true, underline: true },
        borders: { color: true, style: true, weight: true },
        horizontalAlignment: true,
        verticalAlignment: true,
        wrapText: true,
        indentLevel: true,
        textOrientation: true,
      },
    });
    await ctx.sync();
    part.value.forEach((row, r) =>
      out.push(
        row.map((cell, c) => {
          const style = toStyle(cell.format, String(grid.numberFormats![start + r][c]));
          const key = JSON.stringify(style);
          if (!seen.has(key)) seen.set(key, style);
          return seen.get(key)!;
        }),
      ),
    );
  }
  return out;
}
