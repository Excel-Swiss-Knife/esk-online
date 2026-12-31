/** Copia come: un intervallo in forma di testo (frmCopyRangeAs, RangeToTxt e frmExportRangeToASCII in VBA). */
import { readCell, valueToText, type Grid } from "./cells";
import { fromSerial } from "./sql";

export const COPY_FORMATS = ["delimited", "markdown", "jsonObjects", "jsonArrays", "ascii"] as const;
export type CopyFormat = (typeof COPY_FORMATS)[number];

export interface CopyAsOptions {
  format: CopyFormat;
  delimiter: string;
  alwaysQuote: boolean;
  /** Le intestazioni di markdown e JSON: nessuna (col1, col2…), la prima riga o la riga sopra l'intervallo. */
  header: "none" | "first" | "above";
  /** Il testo come si vede nel foglio invece del valore. */
  displayed: boolean;
  /** Caratteri della cornice ASCII; vuoti = senza. */
  rowSeparator: string;
  columnSeparator: string;
  /** Uno spazio ai lati di ogni valore ASCII. */
  padding: boolean;
}

const EOL = "\r\n";
const lines = (s: string) => s.split(/\r\n|\r|\n/);

/** Il valore da mettere in JSON, dove numeri e valori logici restano tali. */
type Plain = string | number | boolean | null;

function plainValue(grid: Grid, r: number, c: number, displayed: boolean): Plain {
  const cell = readCell(grid, r, c);
  const shown = grid.text?.[r]?.[c] ?? "";
  // Una colonna troppo stretta mostra ####
  if (displayed) return shown !== "" && !/^#+$/.test(shown) ? shown : cell.text;
  if (grid.errors?.[r]?.[c]) return null;
  if (cell.isEmpty) return "";
  if (!cell.isDate) return cell.value;
  const { date, time } = fromSerial(cell.value as number);
  const value = cell.value as number;
  return value < 1 ? time : value % 1 === 0 ? date : `${date}T${time}`;
}

/** Il valore per i formati di solo testo: come lo scriverebbe Excel, errori compresi. */
function textValue(grid: Grid, r: number, c: number, displayed: boolean): string {
  const v = plainValue(grid, r, c, displayed);
  if (v === null || typeof v === "boolean") return grid.text?.[r]?.[c] || valueToText(grid.values[r][c]);
  return valueToText(v, grid.decimalSeparator);
}

function quote(s: string, o: CopyAsOptions): string {
  return o.alwaysQuote || s.includes(o.delimiter) || /["\r\n]/.test(s) ? `"${s.replaceAll('"', '""')}"` : s;
}

/** Le barre rovesciate vanno prima, altrimenti "\|" diventerebbe di nuovo un separatore. */
const escapeMarkdown = (s: string) => lines(s.replaceAll("\\", "\\\\").replaceAll("|", "\\|")).join("<br>");

/** In un oggetto JSON due chiavi uguali farebbero perdere un valore. */
export function uniqueKeys(names: string[]): string[] {
  const used = new Set<string>();
  return names.map((x, i) => {
    const base = x.trim() || `col${i + 1}`;
    let key = base;
    for (let n = 2; used.has(key); n++) key = `${base}_${n}`;
    used.add(key);
    return key;
  });
}

function ascii(rows: string[][], o: CopyAsOptions): string {
  const cells = rows.map((row) => row.map(lines));
  // Per code point: un'emoji vale un carattere
  const length = (s: string) => [...s].length;
  const widths = rows[0].map((_, c) => cells.reduce((n, row) => row[c].reduce((m, x) => Math.max(m, length(x)), n), 0));
  const pad = o.padding ? " " : "";
  const side = o.columnSeparator;
  // Senza cornice né spazi le colonne si toccherebbero
  const between = side || (pad ? "" : " ");
  const total = widths.reduce((n, w) => n + w + pad.length * 2, 0) + between.length * (widths.length - 1) + side.length * 2;
  const rule = o.rowSeparator && o.rowSeparator.repeat(total);
  const out = rule ? [rule] : [];
  for (const row of cells) {
    const height = Math.max(...row.map((x) => x.length));
    for (let i = 0; i < height; i++) {
      const text = row.map((x, c) => pad + (x[i] ?? "") + " ".repeat(widths[c] - length(x[i] ?? "")) + pad).join(between);
      out.push(side ? side + text + side : text.trimEnd());
    }
    if (rule) out.push(rule);
  }
  return out.join(EOL);
}

export interface CopyAsResult {
  text: string;
  /** Righe di dati, senza le intestazioni. */
  rows: number;
}

/**
 * @param above la riga sopra l'intervallo, se le intestazioni stanno lì
 * @param maxRows righe di dati al massimo, per l'anteprima
 */
export function copyAs(grid: Grid, o: CopyAsOptions, above?: Grid, maxRows = Infinity): CopyAsResult {
  const all = grid.values.map((_, r) => r);
  const width = grid.values[0]?.length ?? 0;
  const visible = (r: number, c: number) => !grid.hidden?.(r, c);
  const cols = Array.from({ length: width }, (_, c) => c).filter((c) => all.some((r) => visible(r, c)));
  if (!cols.length) return { text: "", rows: 0 };
  // La riga di intestazione serve anche se è nascosta
  const titled = o.format === "markdown" || o.format === "jsonObjects";
  const headerFirst = titled && o.header === "first";
  const body = all.filter((r) => !(headerFirst && r === 0) && cols.some((c) => visible(r, c))).slice(0, maxRows);
  const text = (r: number) => cols.map((c) => textValue(grid, r, c, o.displayed));
  const plain = (r: number) => cols.map((c) => plainValue(grid, r, c, o.displayed));
  const titles = () =>
    cols.map((c, i) => (o.header === "first" ? textValue(grid, 0, c, true) : o.header === "above" && above ? textValue(above, 0, c, true) : `col${i + 1}`));

  const result = (s: string) => ({ text: s, rows: body.length });
  const list = (items: string[]) => (items.length ? `[${EOL}${items.join(`,${EOL}`)}${EOL}]` : "[]");
  switch (o.format) {
    case "delimited":
      return result(body.map((r) => text(r).map((x) => quote(x, o)).join(o.delimiter)).join(EOL));
    case "markdown": {
      const line = (x: string[]) => `| ${x.join(" | ")} |`;
      return result([line(titles().map(escapeMarkdown)), line(cols.map(() => "---")), ...body.map((r) => line(text(r).map(escapeMarkdown)))].join(EOL));
    }
    case "jsonArrays":
      return result(list(body.map((r) => `  [${plain(r).map((x) => JSON.stringify(x)).join(", ")}]`)));
    case "jsonObjects": {
      const keys = uniqueKeys(titles()).map((k) => JSON.stringify(k));
      return result(list(body.map((r) => `  {${EOL}${plain(r).map((x, i) => `    ${keys[i]}: ${JSON.stringify(x)}`).join(`,${EOL}`)}${EOL}  }`)));
    }
    case "ascii":
      return result(body.length ? ascii(body.map(text), o) : "");
  }
}
