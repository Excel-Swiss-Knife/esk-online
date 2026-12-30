import { describe, expect, it } from "vitest";
import {
  analyzeSqlColumns,
  cleanColumnName,
  cleanColumnNames,
  cleanTableName,
  generateSql,
  invalidColumnNames,
  parseSqlPreset,
  serializeSqlPreset,
  suggestTableName,
  type Grid,
  type SqlDialect,
  type SqlOptions,
} from "../src";

const grid: Grid = {
  values: [
    ["Cliente", "Importo", "Data ordine", "Attivo", "Consegna"],
    ["D'Angelo", 12.5, 46386, true, 46386.5],
    ["", "", "", "", ""],
    ["C:\\dati €", 1000, "", false, 46387],
  ],
  numberFormats: [
    ["General", "General", "General", "General", "General"],
    ["General", "0.00", "dd/mm/yyyy", "General", "dd/mm/yyyy hh:mm"],
    ["General", "0.00", "dd/mm/yyyy", "General", "dd/mm/yyyy hh:mm"],
    ["General", "0.00", "dd/mm/yyyy", "General", "dd/mm/yyyy hh:mm"],
  ],
};

function run(g: Grid, dialect: SqlDialect, o: Partial<SqlOptions> = {}, limit?: number) {
  const infos = analyzeSqlColumns(g);
  const names = cleanColumnNames(infos.map((i) => i.header));
  const cols = infos.map((i, index) => ({ index, name: names[index], kind: i.kind, length: "" }));
  return generateSql(g, cols, infos, { dialect, table: "Vendite", mode: "insert", separate: true, ...o }, limit);
}
const lines = (sql: string) => sql.trim().split("\r\n");

describe("nomi SQL", () => {
  it("toglie accenti e simboli ed evita le parole riservate", () => {
    expect(cleanColumnName("Città (sede)")).toBe("Citta _sede_");
    expect(cleanColumnName("2026")).toBe("c_2026");
    expect(cleanColumnName("Date")).toBe("c_Date");
    expect(cleanColumnName("")).toBe("c_");
    expect(cleanTableName("dbo.Order")).toBe("dbo.tbl_Order");
    expect(suggestTableName("Vendite 1.5")).toBe("Vendite 1_5");
  });
  it("rende diversi i nomi uguali e segnala quelli non validi", () => {
    expect(cleanColumnNames(["Nome", "nome", "NOME"])).toEqual(["Nome", "nome_2", "NOME_3"]);
    expect(invalidColumnNames(["Nome", "Città", "nome", "Importo"])).toEqual([0, 1, 2]);
  });
});

describe("tipi delle colonne", () => {
  it("guarda tutte le righe", () => {
    expect(analyzeSqlColumns(grid).map((c) => c.kind)).toEqual(["text", "number", "date", "boolean", "datetime"]);
    expect(analyzeSqlColumns({ values: [["A"], [1], ["x"]] })[0].kind).toBe("text");
    expect(analyzeSqlColumns({ values: [[""], [""]] })[0]).toMatchObject({ header: "Column_1", kind: "text" });
  });
  it("un orario senza data resta testo", () => {
    const g: Grid = { values: [["Ora"], [0.5]], numberFormats: [["General"], ["hh:mm"]], text: [["Ora"], ["12:00"]] };
    expect(lines(run(g, "postgresql").sql)[1]).toBe("    VALUES ('12:00');");
  });
});

describe("INSERT per database", () => {
  const row = (d: SqlDialect, n = 1) => lines(run(grid, d).sql).filter((l) => l.startsWith("    VALUES"))[n - 1];
  it("Oracle", () => {
    expect(lines(run(grid, "oracle").sql)[0]).toBe('INSERT INTO Vendite (Cliente, Importo, "Data ordine", Attivo, Consegna)');
    expect(row("oracle")).toBe("    VALUES ('D''Angelo', 12.5, DATE '2026-12-30', 1, TO_DATE('2026-12-30 12:00:00', 'YYYY-MM-DD HH24:MI:SS'));");
    expect(run(grid, "oracle").sql).toMatch(/COMMIT;\r\n$/);
  });
  it("SQL Server: date indipendenti dalla lingua e N per i caratteri speciali", () => {
    expect(row("sqlserver")).toBe("    VALUES ('D''Angelo', 12.5, '20261230', 1, '2026-12-30T12:00:00');");
    expect(row("sqlserver", 2)).toBe("    VALUES (N'C:\\dati €', 1000, NULL, 0, '2026-12-31T00:00:00');");
    expect(run(grid, "sqlserver").sql).toContain("[Data ordine]");
  });
  it("Access: niente commenti né righe multiple", () => {
    const sql = run(grid, "access", { separate: false, comment: "ciao" }).sql;
    expect(sql).not.toContain("/*");
    expect(sql.match(/INSERT INTO/g)).toHaveLength(2);
    expect(sql).toContain("#12/30/2026#, TRUE, #12/30/2026 12:00:00#");
  });
  it("MySQL raddoppia le barre rovesciate", () => {
    expect(row("mysql", 2)).toContain("'C:\\\\dati €'");
    expect(run(grid, "mysql").sql).toContain("`Data ordine`");
  });
  it("SQLite: date come testo, in una transazione", () => {
    expect(row("sqlite")).toBe("    VALUES ('D''Angelo', 12.5, '2026-12-30', 1, '2026-12-30 12:00:00');");
    expect(run(grid, "sqlite").sql).toMatch(/^BEGIN TRANSACTION;/);
  });
});

describe("struttura del codice", () => {
  it("salta le righe vuote e conta gli errori", () => {
    const g: Grid = { values: [["A"], ["#N/A"], [""]], errors: [[false], [true], [false]] };
    const r = run(g, "oracle");
    expect(r).toMatchObject({ rows: 1, emptyRows: 1, errors: 1, problems: [] });
    expect(r.sql).toContain("VALUES (NULL);");
  });
  it("unisce le righe, al massimo 1000 per istruzione", () => {
    const g: Grid = { values: [["N"], ...Array.from({ length: 1500 }, (_, i) => [i])] };
    const sql = run(g, "sqlserver", { separate: false }).sql;
    expect(sql.match(/INSERT INTO/g)).toHaveLength(2);
    expect(sql).toContain("        (999);\r\nINSERT INTO");
    expect(sql).toContain("        (1499);");
  });
  it("crea, ricrea e svuota la tabella", () => {
    expect(run(grid, "postgresql", { mode: "recreate" }).sql).toContain(
      'DROP TABLE IF EXISTS Vendite;\r\nCREATE TABLE Vendite (\r\n    Cliente VARCHAR(50),\r\n    Importo NUMERIC,\r\n    "Data ordine" DATE,\r\n    Attivo BOOLEAN,\r\n    Consegna TIMESTAMP\r\n);',
    );
    expect(run(grid, "sqlserver", { mode: "create" }).sql).toContain("Cliente NVARCHAR(50),");
    expect(run(grid, "oracle", { mode: "empty" }).sql).toMatch(/^TRUNCATE TABLE Vendite;/);
    expect(run(grid, "access", { mode: "empty" }).sql).toMatch(/^DELETE FROM Vendite;/);
  });
  it("segnala i valori incompatibili con il tipo, anche oltre il limite dell'anteprima", () => {
    const g: Grid = { values: [["N"], [1], ["2,5"], ["abc"]] };
    const infos = analyzeSqlColumns(g);
    const r = generateSql(g, [{ index: 0, name: "N", kind: "number", length: "10,2" }], infos, { dialect: "mysql", table: "T", mode: "create", separate: true }, 1);
    expect(r.problems).toEqual([{ row: 3, col: 0, text: "abc" }]);
    expect(r.rows).toBe(3);
    expect(r.sql.match(/INSERT/g)).toHaveLength(1);
    expect(r.sql).toContain("N DECIMAL(10,2)");
  });
  it("ignora le righe nascoste", () => {
    expect(run({ ...grid, hidden: (r) => r === 1 }, "oracle").rows).toBe(1);
  });
});

describe("preset", () => {
  it("si salva e si rilegge", () => {
    const p = { table: "Vendite", columns: [{ position: 1, include: true, name: "Cliente", kind: "text" as const, length: "80" }, { position: 2, include: false, name: "Data ordine", kind: "date" as const, length: "" }] };
    expect(parseSqlPreset(serializeSqlPreset(p))).toEqual(p);
    expect(parseSqlPreset(serializeSqlPreset(p, true))).toEqual(p);
  });
  it("legge quelli di ESK desktop", () => {
    expect(parseSqlPreset("Definizione delle colonne per la tabella: Ordini\r\n1|1|Codice|0|\r\n2|0|Nota|1|50\r\n\r\n")).toEqual({
      table: "Ordini",
      columns: [
        { position: 1, include: true, name: "Codice", kind: "number", length: "" },
        { position: 2, include: false, name: "Nota", kind: "text", length: "50" },
      ],
    });
    expect(parseSqlPreset("altro")).toBeNull();
  });
});
