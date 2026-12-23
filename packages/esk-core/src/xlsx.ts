/**
 * Scrittura di file .xlsx, .csv e .zip in memoria.
 *
 * Un add-in non può salvare su disco e, in Excel sul web, non può nemmeno farsi dare il file
 * .xlsx aperto (getFileAsync lì restituisce solo PDF). I file si costruiscono quindi dai valori
 * e dai formati letti con Office.js.
 */
import { strToU8, zipSync, type Zippable } from "fflate";
import { columnLetter } from "./address";
import type { CellValue } from "./types";

export interface BorderSide {
  style: string;
  color?: string;
}

/** Formato di una cella, con i valori già nella notazione di SpreadsheetML. Colori come "#RRGGBB". */
export interface CellStyle {
  numberFormat?: string;
  font?: { name?: string; size?: number; color?: string; bold?: boolean; italic?: boolean; strike?: boolean; underline?: string };
  fill?: string;
  border?: { left?: BorderSide; right?: BorderSide; top?: BorderSide; bottom?: BorderSide };
  alignment?: { horizontal?: string; vertical?: string; wrapText?: boolean; indent?: number; textRotation?: number };
}

export interface XlsxCell {
  value: CellValue;
  isError?: boolean;
  style?: CellStyle;
}

export interface XlsxSheet {
  name: string;
  /** Matrice delle celle; undefined = cella assente. */
  rows: (XlsxCell | undefined)[][];
  /** Larghezza delle colonne in punti. */
  colWidths?: (number | undefined)[];
  /** Altezza delle righe in punti. */
  rowHeights?: (number | undefined)[];
  /** Posizione della prima cella nel foglio (da 0). */
  origin?: { row: number; col: number };
}

/** Testo per XML: gli a capo restano, gli altri caratteri di controllo si scrivono _xHHHH_ come fa Excel. */
function xml(s: string): string {
  return s
    .replace(/_(?=x[0-9A-Fa-f]{4}_)/g, "_x005F_")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/\r/g, "_x000D_")
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, (c) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`)
    // Metà isolate di una coppia surrogata (niente lookbehind: i Safari meno recenti non lo leggono)
    .replace(/[\ud800-\udbff][\udc00-\udfff]|[\ud800-\udfff]/g, (c) => (c.length === 2 ? c : "\ufffd"));
}

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/** Gli unici errori che si possono scrivere come valore costante. */
const ERRORS = new Set(["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"]);

const argb = (c: string) => `FF${c.replace("#", "").toUpperCase()}`;

/** Elenco senza ripetizioni che restituisce la posizione di ogni voce. */
class Pool {
  readonly items: string[];
  private readonly index = new Map<string, number>();
  constructor(initial: string[]) {
    this.items = [...initial];
    initial.forEach((x, i) => this.index.set(x, i));
  }
  add(x: string): number {
    let i = this.index.get(x);
    if (i === undefined) {
      i = this.items.push(x) - 1;
      this.index.set(x, i);
    }
    return i;
  }
}

const DEFAULT_FONT = '<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>';
const DEFAULT_XF = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';

class Styles {
  private readonly formats = new Pool([]);
  private readonly fonts = new Pool([DEFAULT_FONT]);
  private readonly fills = new Pool(['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']);
  private readonly borders = new Pool(["<border><left/><right/><top/><bottom/><diagonal/></border>"]);
  private readonly xfs = new Pool([DEFAULT_XF]);
  private readonly cache = new Map<CellStyle, number>();

  id(style: CellStyle | undefined): number {
    if (!style) return 0;
    let id = this.cache.get(style);
    if (id === undefined) {
      id = this.xfs.add(this.xf(style));
      this.cache.set(style, id);
    }
    return id;
  }

  private xf(s: CellStyle): string {
    const nf = s.numberFormat && s.numberFormat !== "General" ? 164 + this.formats.add(s.numberFormat) : 0;
    const font = s.font ? this.fonts.add(this.font(s.font)) : 0;
    const fill = s.fill
      ? this.fills.add(`<fill><patternFill patternType="solid"><fgColor rgb="${argb(s.fill)}"/><bgColor indexed="64"/></patternFill></fill>`)
      : 0;
    const border = s.border ? this.borders.add(this.border(s.border)) : 0;
    const a = s.alignment;
    const align = a
      ? [
          a.horizontal && ` horizontal="${a.horizontal}"`,
          a.vertical && ` vertical="${a.vertical}"`,
          a.textRotation && ` textRotation="${a.textRotation}"`,
          a.wrapText && ' wrapText="1"',
          a.indent && ` indent="${a.indent}"`,
        ]
          .filter(Boolean)
          .join("")
      : "";
    const attrs =
      `numFmtId="${nf}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"` +
      (nf ? ' applyNumberFormat="1"' : "") +
      (font ? ' applyFont="1"' : "") +
      (fill ? ' applyFill="1"' : "") +
      (border ? ' applyBorder="1"' : "");
    return align ? `<xf ${attrs} applyAlignment="1"><alignment${align}/></xf>` : `<xf ${attrs}/>`;
  }

  private font(f: NonNullable<CellStyle["font"]>): string {
    return (
      "<font>" +
      (f.bold ? "<b/>" : "") +
      (f.italic ? "<i/>" : "") +
      (f.strike ? "<strike/>" : "") +
      (f.underline ? `<u val="${f.underline}"/>` : "") +
      `<sz val="${f.size ?? 11}"/>` +
      (f.color ? `<color rgb="${argb(f.color)}"/>` : "") +
      `<name val="${xml(f.name ?? "Calibri")}"/></font>`
    );
  }

  private border(b: NonNullable<CellStyle["border"]>): string {
    const side = (name: "left" | "right" | "top" | "bottom") => {
      const s = b[name];
      return s ? `<${name} style="${s.style}"><color ${s.color ? `rgb="${argb(s.color)}"` : 'auto="1"'}/></${name}>` : `<${name}/>`;
    };
    return `<border>${side("left")}${side("right")}${side("top")}${side("bottom")}<diagonal/></border>`;
  }

  toXml(): string {
    const list = (tag: string, items: string[]) => `<${tag} count="${items.length}">${items.join("")}</${tag}>`;
    const numFmts = this.formats.items.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${xml(f)}"/>`);
    return (
      `${HEAD}<styleSheet xmlns="${MAIN_NS}">` +
      (numFmts.length ? list("numFmts", numFmts) : "") +
      list("fonts", this.fonts.items) +
      list("fills", this.fills.items) +
      list("borders", this.borders.items) +
      list("cellStyleXfs", ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>']) +
      list("cellXfs", this.xfs.items) +
      list("cellStyles", ['<cellStyle name="Normal" xfId="0" builtinId="0"/>']) +
      "</styleSheet>"
    );
  }
}

function cellXml(ref: string, cell: XlsxCell, styleId: number): string {
  const s = styleId ? ` s="${styleId}"` : "";
  const v = cell.value;
  if (v === "") return styleId ? `<c r="${ref}"${s}/>` : "";
  if (typeof v === "number") return `<c r="${ref}"${s}><v>${v}</v></c>`;
  if (typeof v === "boolean") return `<c r="${ref}"${s} t="b"><v>${v ? 1 : 0}</v></c>`;
  if (cell.isError && ERRORS.has(v)) return `<c r="${ref}"${s} t="e"><v>${xml(v)}</v></c>`;
  return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xml(v)}</t></is></c>`;
}

/** Punti → larghezza in caratteri di SpreadsheetML (con Calibri 11 un carattere è largo 7 pixel). */
const charWidth = (points: number) => Math.round(((points * 96) / 72 / 7) * 256) / 256;

function sheetXml(sheet: XlsxSheet, styles: Styles): string {
  const { row: r0, col: c0 } = sheet.origin ?? { row: 0, col: 0 };
  const cols = (sheet.colWidths ?? [])
    .map((w, i) => (w === undefined ? "" : `<col min="${c0 + i + 1}" max="${c0 + i + 1}" width="${charWidth(w)}" customWidth="1"/>`))
    .join("");
  const rows = sheet.rows.map((cells, r) => {
    const n = r0 + r + 1;
    const h = sheet.rowHeights?.[r];
    const body = cells.map((cell, c) => (cell ? cellXml(`${columnLetter(c0 + c)}${n}`, cell, styles.id(cell.style)) : "")).join("");
    if (!body && h === undefined) return "";
    return `<row r="${n}"${h === undefined ? "" : ` ht="${h}" customHeight="1"`}>${body}</row>`;
  });
  return `${HEAD}<worksheet xmlns="${MAIN_NS}">${cols ? `<cols>${cols}</cols>` : ""}<sheetData>${rows.join("")}</sheetData></worksheet>`;
}

/** Cartella di lavoro .xlsx con un solo foglio. */
export function buildXlsx(sheet: XlsxSheet): Uint8Array<ArrayBuffer> {
  const styles = new Styles();
  const ws = sheetXml(sheet, styles);
  const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${REL_NS}/${type}" Target="${target}"/>`;
  const rels = (items: string) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;
  const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml";
  const parts: Record<string, string> = {
    "[Content_Types].xml":
      `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${ct}.worksheet+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/></Types>`,
    "_rels/.rels": rels(rel("rId1", "officeDocument", "xl/workbook.xml")),
    "xl/workbook.xml": `${HEAD}<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="${xml(sheet.name)}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": rels(rel("rId1", "worksheet", "worksheets/sheet1.xml") + rel("rId2", "styles", "styles.xml")),
    "xl/worksheets/sheet1.xml": ws,
    "xl/styles.xml": styles.toXml(),
  };
  return zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, strToU8(v)])));
}

/** Testo con delimitatore, UTF-8 con BOM perché Excel riconosca le lettere accentate. */
export function buildCsv(rows: string[][], separator: string): Uint8Array<ArrayBuffer> {
  const quote = (s: string) => (/["\r\n]/.test(s) || (separator !== "" && s.includes(separator)) ? `"${s.replaceAll('"', '""')}"` : s);
  return strToU8("\ufeff" + rows.map((r) => r.map(quote).join(separator) + "\r\n").join(""));
}

/** Archivio .zip; gli .xlsx sono già compressi e si aggiungono così come sono. */
export function buildZip(files: { name: string; data: Uint8Array }[]): Uint8Array<ArrayBuffer> {
  const entries: Zippable = {};
  for (const f of files) entries[f.name] = [f.data, { level: f.name.endsWith(".xlsx") ? 0 : 6 }];
  return zipSync(entries);
}
