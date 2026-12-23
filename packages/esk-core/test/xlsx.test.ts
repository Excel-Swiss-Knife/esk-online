import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { buildCsv, buildXlsx, buildZip, type CellStyle } from "../src";

const open = (data: Uint8Array) => {
  const files = unzipSync(data);
  return (name: string) => strFromU8(files[name]);
};

describe("buildXlsx", () => {
  it("mantiene i tipi: testo che sembra numero o formula, numeri, booleani, errori", () => {
    const part = open(buildXlsx({ name: "A&B", rows: [[{ value: "007" }, { value: "=1+1" }, { value: 1.5 }, { value: true }, { value: "#N/A", isError: true }, { value: "#N/A" }]] }));
    const ws = part("xl/worksheets/sheet1.xml");
    expect(ws).toContain('<c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c>');
    expect(part("xl/sharedStrings.xml")).toContain('<si><t xml:space="preserve">007</t></si><si><t xml:space="preserve">=1+1</t></si>');
    expect(ws).toContain('<c r="C1"><v>1.5</v></c><c r="D1" t="b"><v>1</v></c><c r="E1" t="e"><v>#N/A</v></c>');
    expect(ws).toContain('<c r="F1" t="s">');
    expect(part("xl/workbook.xml")).toContain('name="A&amp;B"');
  });
  it("codifica i caratteri non ammessi in XML", () => {
    const ws = open(buildXlsx({ name: "x", rows: [[{ value: "a\u0001<b>\n_x0041_" }]] }))("xl/sharedStrings.xml");
    expect(ws).toContain("a_x0001_&lt;b&gt;\n_x005F_x0041_");
  });
  it("riusa gli stili uguali e rispetta posizione, larghezze e altezze", () => {
    const style = (): CellStyle => ({ numberFormat: "0.00", fill: "#ffff00", font: { bold: true } });
    const part = open(buildXlsx({ name: "x", rows: [[{ value: 1, style: style() }, { value: 2, style: style() }]], colWidths: [52.5, undefined], rowHeights: [30], origin: { row: 2, col: 1 } }));
    expect(part("xl/styles.xml")).toContain('<cellXfs count="2">');
    const ws = part("xl/worksheets/sheet1.xml");
    expect(ws).toContain('<cols><col min="2" max="2" width="10" customWidth="1"/></cols>');
    expect(ws).toContain('<row r="3" ht="30" customHeight="1"><c r="B3" s="1"><v>1</v></c><c r="C3" s="1"><v>2</v></c></row>');
  });
});

describe("buildXlsx, formule e tabelle", () => {
  it("scrive la formula con il suo risultato e chiede il ricalcolo", () => {
    const part = open(buildXlsx({ name: "x", rows: [[{ value: "a", formula: '=IF(B1<2,"a","b")' }, { value: 1, formula: "=0+1" }]] }));
    expect(part("xl/worksheets/sheet1.xml")).toContain('<c r="A1" t="str"><f>IF(B1&lt;2,&quot;a&quot;,&quot;b&quot;)</f><v>a</v></c><c r="B1"><f>0+1</f><v>1</v></c>');
    expect(part("xl/workbook.xml")).toContain('fullCalcOnLoad="1"');
  });
  it("scrive celle unite, regole e tabella", () => {
    const table = { name: "T", style: "TableStyleMedium2", firstColumn: false, lastColumn: false, bandedRows: true, bandedColumns: false, filterButton: true };
    const rules = [{ areas: [{ row: 1, col: 0, rows: 1, cols: 1 }], stopIfTrue: false, style: { fill: "#FF0000" }, attributes: { type: "expression" }, formulas: ["A2>1"] }];
    const part = open(buildXlsx({ name: "x", rows: [[{ value: "h1" }, { value: "h2" }], [{ value: 1 }, { value: 2 }]], merges: [{ row: 5, col: 0, rows: 1, cols: 2 }], rules, table }));
    const ws = part("xl/worksheets/sheet1.xml");
    expect(ws).toMatch(/<\/sheetData><mergeCells.*A6:B6.*<conditionalFormatting sqref="A2"><cfRule type="expression" dxfId="0" priority="1"><formula>A2&gt;1<.*<tableParts/);
    expect(part("xl/tables/table1.xml")).toContain('ref="A1:B2"');
    expect(part("xl/tables/table1.xml")).toContain('<tableColumn id="2" name="h2"/>');
  });
});

describe("buildCsv e buildZip", () => {
  it("mette tra virgolette solo dove serve", () => {
    const csv = buildCsv([["a;b", 'di "c"', "d"], ["1", "", "x\ny"]], ";");
    expect([...csv.slice(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
    expect(strFromU8(csv.slice(3))).toBe('"a;b";"di ""c""";d\r\n1;;"x\ny"\r\n');
  });
  it("conserva i nomi accentati nello zip", () => {
    expect(Object.keys(unzipSync(buildZip([{ name: "Città.csv", data: buildCsv([["a"]], ";") }])))).toEqual(["Città.csv"]);
  });
});
