/**
 * Genera codice SQL (INSERT) da intervallo — porting di frmGenerateSQL (ESK 27.0.0).
 * La prima riga dei dati contiene le intestazioni. Le differenze da VBA sono in docs/porting-notes.md.
 */
import { readCell, valueToText, type Cell, type Grid } from "./cells";
import { SQL_RESERVED } from "./sqlReserved";

export const SQL_DIALECTS = ["oracle", "sqlserver", "access", "mysql", "postgresql", "sqlite"] as const;
export type SqlDialect = (typeof SQL_DIALECTS)[number];

/** I primi tre sono nell'ordine di ESK desktop: i preset salvano la posizione. */
export const SQL_KINDS = ["number", "text", "date", "datetime", "boolean"] as const;
export type SqlKind = (typeof SQL_KINDS)[number];

/** Che cosa scrivere prima degli INSERT: niente, svuota la tabella, creala, eliminala e ricreala. */
export type SqlTableMode = "insert" | "empty" | "create" | "recreate";

export interface SqlColumn {
  /** Posizione nell'intervallo, da 0. */
  index: number;
  name: string;
  kind: SqlKind;
  /** Lunghezza del testo ("50") o precisione del numero ("10,2"). Vuota = automatica. */
  length: string;
}

export interface SqlOptions {
  dialect: SqlDialect;
  table: string;
  mode: SqlTableMode;
  /** Un INSERT per ogni riga. In Access è sempre così. */
  separate: boolean;
  /** Commento in testa al codice. Access non accetta commenti. */
  comment?: string;
}

/** Tutto ciò che si ricava dai dati di una colonna. */
export interface SqlColumnInfo {
  header: string;
  kind: SqlKind;
  /** Lunghezza del testo più lungo. */
  maxLength: number;
  /** Contiene caratteri fuori da Windows-1252/Latin-1, come € o lettere greche. */
  wide: boolean;
  /** Colonna nascosta, se le celle nascoste vanno ignorate. */
  hidden: boolean;
}

export interface SqlProblem {
  /** Posizione nell'intervallo, intestazione compresa. */
  row: number;
  col: number;
  text: string;
}

export interface SqlResult {
  sql: string;
  /** Righe di dati trasformate in INSERT. */
  rows: number;
  /** Righe completamente vuote, saltate. */
  emptyRows: number;
  /** Celle con un errore di Excel, scritte come NULL. */
  errors: number;
  /** Celle che non si possono scrivere con il tipo scelto per la colonna. Se ce ne sono, il codice non va usato. */
  problems: SqlProblem[];
}

/** Righe per istruzione: SQL Server non ne accetta più di 1000, e agli altri un'istruzione più corta non nuoce. */
const ROWS_PER_INSERT = 1000;
const DEFAULT_LENGTH = 50;

const LETTERS: Record<string, string> = { Æ: "A", æ: "a", Ø: "O", ø: "o" };

function cleanPart(s: string, prefix: string): string {
  const folded = s
    .trim()
    .replace(/[ÆæØø]/g, (c) => LETTERS[c])
    .normalize("NFD")
    .replace(/\p{M}/gu, "")
    .replace(/[^A-Za-z0-9 #$@]/gu, "_");
  const name = /^[A-Za-z]/.test(folded) ? folded : prefix + folded;
  return SQL_RESERVED.has(name.toUpperCase()) ? prefix + name : name;
}

/** Nome valido secondo lo standard SQL (SQLClean in VBA): senza accenti, simboli e parole riservate. */
export const cleanColumnName = (s: string): string => cleanPart(s, "c_");
/** Come cleanColumnName, ma il punto separa lo schema dalla tabella: dbo.Vendite. */
export const cleanTableName = (s: string): string => s.split(".").map((x) => cleanPart(x, "tbl_")).join(".");
/** Nome di tabella proposto a partire dal nome del foglio, dove un punto non indica uno schema. */
export const suggestTableName = (sheet: string): string => cleanPart(sheet, "tbl_");

/** Nomi di colonna validi e tutti diversi. */
export function cleanColumnNames(names: string[]): string[] {
  const used = new Set<string>();
  return names.map((n) => {
    const base = cleanColumnName(n);
    let name = base;
    for (let i = 2; used.has(name.toUpperCase()); i++) name = `${base}_${i}`;
    used.add(name.toUpperCase());
    return name;
  });
}

/** Posizioni dei nomi non validi o ripetuti. */
export function invalidColumnNames(names: string[]): number[] {
  const count = new Map<string, number>();
  for (const n of names) count.set(n.toUpperCase(), (count.get(n.toUpperCase()) ?? 0) + 1);
  return names.flatMap((n, i) => (n !== cleanColumnName(n) || count.get(n.toUpperCase())! > 1 ? [i] : []));
}

/** Tipo di una cella; una data prima del giorno 1 è solo un orario, che resta testo. */
function kindOf(cell: Cell): SqlKind {
  if (typeof cell.value === "boolean") return "boolean";
  if (cell.isDate) return (cell.value as number) < 1 ? "text" : (cell.value as number) % 1 ? "datetime" : "date";
  return cell.isNumber ? "number" : "text";
}

/** Intestazione, tipo e lunghezza di ogni colonna, guardando tutte le righe e non solo la prima come in VBA. */
export function analyzeSqlColumns(grid: Grid): SqlColumnInfo[] {
  return (grid.values[0] ?? []).map((_, c) => {
    const kinds = new Set<SqlKind>();
    let maxLength = 0;
    let wide = false;
    for (let r = 1; r < grid.values.length; r++) {
      if (grid.errors?.[r]?.[c] || grid.hidden?.(r, c)) continue;
      const cell = readCell(grid, r, c);
      if (cell.isEmpty) continue;
      kinds.add(kindOf(cell));
      maxLength = Math.max(maxLength, cell.text.length);
      wide ||= /[^\u0000-\u00ff]/.test(cell.text);
    }
    if (kinds.has("datetime")) kinds.delete("date");
    const header = grid.errors?.[0]?.[c] ? "" : readCell(grid, 0, c).text.trim();
    return { header: header || `Column_${c + 1}`, kind: kinds.size === 1 ? [...kinds][0] : "text", maxLength, wide, hidden: !!grid.hidden && grid.values.every((_row, r) => grid.hidden!(r, c)) };
  });
}

const DECIMAL: Record<SqlDialect, [plain: string, precise: string]> = {
  oracle: ["NUMBER", "NUMBER"],
  sqlserver: ["FLOAT", "DECIMAL"],
  access: ["DOUBLE", "DECIMAL"],
  mysql: ["DOUBLE", "DECIMAL"],
  postgresql: ["NUMERIC", "NUMERIC"],
  sqlite: ["NUMERIC", "NUMERIC"],
};
const DATE_TYPE: Record<SqlDialect, string> = { oracle: "DATE", sqlserver: "DATE", access: "DATETIME", mysql: "DATE", postgresql: "DATE", sqlite: "TEXT" };
const DATETIME_TYPE: Record<SqlDialect, string> = { oracle: "DATE", sqlserver: "DATETIME2(0)", access: "DATETIME", mysql: "DATETIME", postgresql: "TIMESTAMP", sqlite: "TEXT" };
const BOOLEAN_TYPE: Record<SqlDialect, string> = { oracle: "NUMBER(1)", sqlserver: "BIT", access: "YESNO", mysql: "BOOLEAN", postgresql: "BOOLEAN", sqlite: "INTEGER" };

/** Lunghezza proposta: 50 come in VBA, di più se i dati sono più lunghi. */
export function suggestedLength(maxLength: number): number {
  return [DEFAULT_LENGTH, 100, 255, 500, 1000, 2000, 4000].find((n) => maxLength <= n) ?? maxLength;
}

function textType(dialect: SqlDialect, length: number, wide: boolean): string {
  switch (dialect) {
    case "oracle":
      return length > 4000 ? "CLOB" : `VARCHAR2(${length} CHAR)`;
    case "sqlserver":
      return `${wide ? "NVARCHAR" : "VARCHAR"}(${length > (wide ? 4000 : 8000) ? "MAX" : length})`;
    case "access":
      return length > 255 ? "LONGTEXT" : `VARCHAR(${length})`;
    case "mysql":
      return length > 4000 ? "LONGTEXT" : `VARCHAR(${length})`;
    case "postgresql":
      return length > 4000 ? "TEXT" : `VARCHAR(${length})`;
    case "sqlite":
      return "TEXT";
  }
}

/** Tipo di dato da scrivere in CREATE TABLE. */
export function sqlType(dialect: SqlDialect, col: SqlColumn, info: SqlColumnInfo): string {
  const length = /^\s*(\d+)\s*(?:,\s*(\d+)\s*)?$/.exec(col.length);
  switch (col.kind) {
    case "number":
      return length ? `${DECIMAL[dialect][1]}(${length[1]}${length[2] ? `,${length[2]}` : ""})` : DECIMAL[dialect][0];
    case "text":
      return textType(dialect, Number(length?.[1]) || suggestedLength(info.maxLength), info.wide);
    case "date":
      return DATE_TYPE[dialect];
    case "datetime":
      return DATETIME_TYPE[dialect];
    case "boolean":
      return BOOLEAN_TYPE[dialect];
  }
}

/** Mette tra virgolette solo i nomi che ne hanno bisogno: in Oracle e PostgreSQL le virgolette rendono il nome sensibile alle maiuscole. */
function identifier(dialect: SqlDialect, name: string): string {
  const plain = dialect === "oracle" || dialect === "sqlserver" ? /^[A-Za-z][\w$#]*$/ : /^[A-Za-z]\w*$/;
  if (plain.test(name)) return name;
  if (dialect === "mysql") return `\`${name}\``;
  return dialect === "sqlserver" || dialect === "access" ? `[${name}]` : `"${name}"`;
}

/** Data seriale di Excel. Excel crede che il 1900 sia bisestile, quindi prima di marzo 1900 conta un giorno in più. */
export function fromSerial(serial: number): { date: string; time: string } {
  const days = serial < 60 ? serial + 1 : serial;
  const iso = new Date(Math.round((days - 25569) * 86400) * 1000).toISOString();
  return { date: iso.slice(0, 10), time: iso.slice(11, 19) };
}

function dateLiteral(dialect: SqlDialect, date: string, time?: string): string {
  switch (dialect) {
    case "oracle":
      return time ? `TO_DATE('${date} ${time}', 'YYYY-MM-DD HH24:MI:SS')` : `DATE '${date}'`;
    case "sqlserver":
      // Gli unici due formati che non dipendono dalla lingua del server
      return time ? `'${date}T${time}'` : `'${date.replaceAll("-", "")}'`;
    case "access": {
      const [y, m, d] = date.split("-");
      return `#${m}/${d}/${y}${time ? ` ${time}` : ""}#`;
    }
    case "postgresql":
      return time ? `TIMESTAMP '${date} ${time}'` : `DATE '${date}'`;
    default:
      return `'${date}${time ? ` ${time}` : ""}'`;
  }
}

function textLiteral(dialect: SqlDialect, s: string): string {
  const quoted = `'${(dialect === "mysql" ? s.replaceAll("\\", "\\\\") : s).replaceAll("'", "''")}'`;
  // Senza N SQL Server sostituisce con "?" i caratteri che non sono nella sua tabella codici
  return dialect === "sqlserver" && /[^\u0000-\u00ff]/.test(s) ? `N${quoted}` : quoted;
}

const isBooleanAsNumber = (d: SqlDialect) => d === "oracle" || d === "sqlserver" || d === "sqlite";

/** Valore di una cella non vuota come si scrive in SQL; undefined se non è compatibile con il tipo. */
function literalOf(cell: Cell, kind: SqlKind, dialect: SqlDialect, decimalSeparator: string): string | undefined {
  const { value } = cell;
  switch (kind) {
    case "text":
      return textLiteral(dialect, cell.isDate ? cell.text : valueToText(value, decimalSeparator));
    case "number": {
      if (typeof value === "number") return String(value);
      if (typeof value === "boolean") return value ? "1" : "0";
      const s = value.trim();
      return new RegExp(`^-?\\d+(\\${decimalSeparator}\\d+)?$`).test(s) ? s.replace(decimalSeparator, ".") : undefined;
    }
    case "date":
    case "datetime": {
      if (typeof value === "number") {
        // Il 31/12/9999 è l'ultimo giorno che Excel conosce
        if (value < 1 || value >= 2958466) return undefined;
        const { date, time } = fromSerial(kind === "date" ? Math.floor(value) : value);
        return dateLiteral(dialect, date, kind === "date" ? undefined : time);
      }
      // Una data scritta come testo è ambigua (03/04 è marzo o aprile?), tranne nel formato ISO
      const m = typeof value === "string" ? /^(\d{4}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\d|3[01]))(?:[T ](\d\d:\d\d:\d\d))?$/.exec(value.trim()) : null;
      return m ? dateLiteral(dialect, m[1], kind === "date" ? undefined : (m[2] ?? "00:00:00")) : undefined;
    }
    case "boolean": {
      const s = String(value).trim().toLowerCase();
      const b = /^(true|vero|1)$/.test(s) ? true : /^(false|falso|0)$/.test(s) ? false : undefined;
      if (b === undefined) return undefined;
      return isBooleanAsNumber(dialect) ? (b ? "1" : "0") : b ? "TRUE" : "FALSE";
    }
  }
}

/**
 * Genera il codice SQL.
 * @param limit righe di dati da scrivere al massimo (per l'anteprima); i controlli riguardano comunque tutte le righe
 */
export function generateSql(grid: Grid, columns: SqlColumn[], infos: SqlColumnInfo[], o: SqlOptions, limit = Infinity): SqlResult {
  const { dialect } = o;
  const decimal = grid.decimalSeparator ?? ",";
  const table = o.table.split(".").map((x) => identifier(dialect, x)).join(".");
  const names = columns.map((c) => identifier(dialect, c.name)).join(", ");
  const separate = o.separate || dialect === "access";
  const lines: string[] = [];
  const result: SqlResult = { sql: "", rows: 0, emptyRows: 0, errors: 0, problems: [] };

  if (o.comment && dialect !== "access") lines.push(`/* ${o.comment.replaceAll("*/", "* /")} */`, "");
  if (o.mode === "recreate") lines.push(`DROP TABLE ${dialect === "oracle" || dialect === "access" ? "" : "IF EXISTS "}${table};`);
  if (o.mode === "empty") lines.push(`${dialect === "access" || dialect === "sqlite" ? "DELETE FROM" : "TRUNCATE TABLE"} ${table};`);
  if (o.mode === "create" || o.mode === "recreate") {
    const last = columns.length - 1;
    lines.push(`CREATE TABLE ${table} (`, ...columns.map((c, i) => `    ${identifier(dialect, c.name)} ${sqlType(dialect, c, infos[c.index])}${i < last ? "," : ""}`), ");");
  }
  // Senza una transazione SQLite scrive su disco a ogni INSERT; agli altri basta il COMMIT finale, come in VBA
  if (dialect === "sqlite") lines.push("BEGIN TRANSACTION;");

  const insert = `INSERT INTO ${table} (${names})`;
  const pending: string[] = [];
  const flush = () => {
    if (!pending.length) return;
    lines.push(insert, "    VALUES", ...pending.map((v, i) => `        ${v}${i < pending.length - 1 ? "," : ";"}`));
    pending.length = 0;
  };

  for (let r = 1; r < grid.values.length; r++) {
    let filled = false;
    const values: string[] = [];
    if (columns.length && columns.every((c) => grid.hidden?.(r, c.index))) continue;
    for (const c of columns) {
      const cell = readCell(grid, r, c.index);
      if (grid.errors?.[r]?.[c.index]) {
        result.errors++;
        filled = true;
        values.push("NULL");
      } else if (cell.isEmpty) {
        values.push("NULL");
      } else {
        filled = true;
        const v = literalOf(cell, c.kind, dialect, decimal);
        if (v === undefined) result.problems.push({ row: r, col: c.index, text: cell.text });
        values.push(v ?? "NULL");
      }
    }
    if (!filled) {
      result.emptyRows++;
      continue;
    }
    if (result.rows++ >= limit) continue;
    const tuple = `(${values.join(", ")})`;
    if (separate) lines.push(insert, `    VALUES ${tuple};`);
    else if (pending.push(tuple) === ROWS_PER_INSERT) flush();
  }
  flush();
  if (dialect !== "sqlserver" && dialect !== "access") lines.push("", "COMMIT;");
  result.sql = lines.join("\r\n") + "\r\n";
  return result;
}

const PRESET_TITLES = ["Definizione delle colonne per la tabella: ", "Column definitions for table: "];

export interface SqlPreset {
  table: string;
  columns: { position: number; include: boolean; name: string; kind?: SqlKind; length: string }[];
}

/** Preset nel formato .cpr di ESK desktop, che può quindi aprire quelli salvati qui e viceversa. */
export function serializeSqlPreset(p: SqlPreset, english = false): string {
  const rows = p.columns.map((c) => [c.position, c.include ? 1 : 0, c.name, SQL_KINDS.indexOf(c.kind ?? "text"), c.length].join("|"));
  return [PRESET_TITLES[english ? 1 : 0] + p.table, ...rows, ""].join("\r\n");
}

/** null se il file non è un preset. */
export function parseSqlPreset(content: string): SqlPreset | null {
  const [first = "", ...rest] = content.replace(/^\ufeff/, "").split(/\r?\n/);
  const title = PRESET_TITLES.find((x) => first.startsWith(x));
  if (!title) return null;
  const columns = rest
    .map((line) => line.split("|"))
    .filter((f) => f.length >= 5 && /^\d+$/.test(f[0]))
    .map(([position, include, name, kind, length]) => ({ position: Number(position), include: include === "1", name, kind: SQL_KINDS[Number(kind)], length: length.trim() }));
  return { table: first.slice(title.length).trim(), columns };
}
