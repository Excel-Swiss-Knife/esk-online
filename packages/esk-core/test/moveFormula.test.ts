import { describe, expect, it } from "vitest";
import { moveFormula, moveRects, moveRule, type MoveContext } from "../src";

// Intestazione in riga 1, restano le righe 3, 5 e 9 (indici 2, 4, 8) → righe 2, 3 e 4
const file: MoveContext = {
  sheet: "Dati",
  rows: [0, 2, 4, 8],
  cols: [0, 1, 2, 3, 4],
  origin: { row: 0, col: 0 },
  axis: "rows",
  output: "file",
  tables: [{ name: "Tab", data: { row: 1, col: 0, rows: 9, cols: 5 }, headerRow: 0, columns: ["Id", "Città", "Q.tà [pz]", "Prezzo", "Tot"] }],
};
const sheet: MoveContext = { ...file, output: "sheet" };
const at5 = { row: 4, col: 4 };
const f = (formula: string, ctx = file, cell = at5) => moveFormula(formula, cell, ctx);

describe("moveFormula: riferimenti", () => {
  it("segue le celle spostate e conserva i $", () => {
    expect(f("=C5*$D$5+A$1")).toBe("=C3*$D$3+A$1");
    expect(f('=IF(B5="C5",LOG10(C5),TRUE)')).toBe('=IF(B3="C5",LOG10(C3),TRUE)');
    expect(f("=Dati!C5")).toBe("=C3");
  });
  it("restringe gli intervalli alle righe rimaste", () => {
    expect(f("=C5/SUM($C$2:$C$9)")).toBe("=C3/SUM($C$2:$C$4)");
    expect(f("=SUM(C2:C500)")).toBe("=SUM(C2:C4)");
    expect(f("=SUM(C:C)")).toBe("=SUM(C:C)");
  });
  it("celle escluse o fuori: dal foglio di partenza nella cartella, non trasferibili in un file", () => {
    expect(f("=E4+C5")).toBeNull();
    expect(f("=E4+C5", sheet)).toBe("='Dati'!E4+C3");
    expect(f("=C5*$H$1", sheet)).toBe("=C3*'Dati'!$H$1");
    expect(f("=VLOOKUP(A5,$G$1:$H$9,2,FALSE)", sheet)).toBe("=VLOOKUP(A3,'Dati'!$G$1:$H$9,2,FALSE)");
  });
  it("non restringe le colonne: cambierebbe l'indice di CERCA.VERT", () => {
    const noB = { ...file, cols: [0, 2, 3, 4] };
    expect(f("=VLOOKUP(A5,A2:C9,3,FALSE)", noB)).toBeNull();
    expect(f("=C5+D5", noB)).toBe("=B3+C3");
  });
  it("altri fogli: invariati nella cartella, non trasferibili in un file", () => {
    expect(f("=C5*'Listino 2026'!B5", sheet)).toBe("=C3*'Listino 2026'!B5");
    expect(f("=C5*'Listino 2026'!B5")).toBeNull();
    expect(f("=C5*Iva", sheet)).toBe("=C3*Iva");
    expect(f("=C5*Iva")).toBeNull();
  });
  it("rispetta la posizione di arrivo", () => {
    expect(f("=C5", { ...file, origin: { row: 10, col: 2 } })).toBe("=E13");
  });
});

describe("moveFormula: tabelle", () => {
  it("traduce i riferimenti strutturati", () => {
    expect(f("=[@[Q.tà '[pz']]]*Tab[@Prezzo]")).toBe("=C3*D3");
    expect(f("=[@Prezzo]/SUM([Prezzo])")).toBe("=D3/SUM($D$2:$D$4)");
    expect(f("=SUM(Tab[[#This Row],[Id]:[Città]])")).toBe("=SUM(A3:B3)");
    expect(f("=COUNTA(Tab[#All])")).toBe("=COUNTA($A$1:$E$4)");
    expect(f("=ROWS(Tab)")).toBe("=ROWS($A$2:$E$4)");
  });
  it("tabelle di altri fogli", () => {
    expect(f("=SUM(Altra[X])", sheet)).toBe("=SUM(Altra[X])");
    expect(f("=SUM(Altra[X])")).toBeNull();
  });
});

describe("moveFormula: funzioni nei file", () => {
  it("aggiunge il prefisso alle funzioni recenti", () => {
    expect(f("=IFS(C5>1,1)")).toBe("=_xlfn.IFS(C3>1,1)");
    expect(f("=IFS(C5>1,1)", sheet)).toBe("=IFS(C3>1,1)");
  });
  it("rifiuta matrici dinamiche, funzioni sconosciute e posizionali", () => {
    for (const x of ["=UNIQUE(C2:C9)", "=LET(x,C5,x)", "=ESK_GINI(C2:C9)", '=INDIRECT("C5")', "=A5#", "=C5:INDEX(C:C,3)", "=SUM({1,2})", "=SUM(C2:C9 A5:E5)"]) expect(f(x)).toBeNull();
  });
  it("rifiuta le formule in forma di matrice, tranne MATR.SOMMA.PRODOTTO", () => {
    expect(f("=SUM(C2:C9*D2:D9)")).toBeNull();
    expect(f("=SUM(LEN(B2:B9))")).toBeNull();
    expect(f("=SUMPRODUCT((C2:C9>1)*D2:D9)")).toBe("=SUMPRODUCT((C2:C4>1)*D2:D4)");
    expect(f("=SUM(C2:C9*D2:D9)", sheet)).toBe("=SUM(C2:C4*D2:D4)");
  });
});

describe("zone e regole", () => {
  it("sposta le zone", () => {
    expect(moveRects([{ row: 1, col: 0, rows: 2, cols: 2 }, { row: 5, col: 0, rows: 2, cols: 1 }], file)).toEqual([{ row: 1, col: 0, rows: 1, cols: 2 }]);
  });
  const areas = [{ row: 1, col: 0, rows: 9, cols: 5 }];
  it("riscrive la formula per la prima cella rimasta", () => {
    const r = moveRule({ areas, stopIfTrue: false, detail: { kind: "custom", formula: "=$C2>AVERAGE($C$2:$C$10)" } }, file);
    expect(r).toMatchObject({ areas: [{ row: 1, col: 0, rows: 3, cols: 5 }], formulas: ["$C2>AVERAGE($C$2:$C$4)"] });
  });
  it("rifiuta le regole che confrontano righe vicine o celle esterne", () => {
    expect(moveRule({ areas, stopIfTrue: false, detail: { kind: "custom", formula: "=$C2=$C1" } }, file)).toBeNull();
    expect(moveRule({ areas, stopIfTrue: false, detail: { kind: "cellValue", operator: "GreaterThan", formula1: "=$H$1" } }, file)).toBeNull();
  });
  it("regole predefinite e set di icone", () => {
    expect(moveRule({ areas, stopIfTrue: false, detail: { kind: "text", operator: "Contains", text: 'a"b' } }, file)?.formulas).toEqual(['NOT(ISERROR(SEARCH("a""b",A2)))']);
    const icons = { kind: "iconSet" as const, style: "ThreeArrows", reverse: false, iconOnly: false, criteria: ["0", "33", "67"].map((x) => ({ type: "Percent", formula: `=${x}`, operator: "GreaterThanOrEqual" })) };
    expect(moveRule({ areas, stopIfTrue: false, detail: icons }, file)?.scale?.points.map((p) => p.val)).toEqual(["0", "33", "67"]);
    expect(moveRule({ areas, stopIfTrue: false, detail: { ...icons, style: "ThreeStars" } }, file)).toBeNull();
  });
  it("nessuna regola se la zona resta fuori", () => {
    expect(moveRule({ areas: [{ row: 5, col: 0, rows: 1, cols: 1 }], stopIfTrue: false, detail: { kind: "preset", criterion: "Blanks" } }, file)).toBeUndefined();
  });
});
