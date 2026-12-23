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
    expect(ws).toContain('<c r="A1" t="inlineStr"><is><t xml:space="preserve">007</t></is></c>');
    expect(ws).toContain(">=1+1</t>");
    expect(ws).toContain('<c r="C1"><v>1.5</v></c><c r="D1" t="b"><v>1</v></c><c r="E1" t="e"><v>#N/A</v></c>');
    expect(ws).toContain('<c r="F1" t="inlineStr">');
    expect(part("xl/workbook.xml")).toContain('name="A&amp;B"');
  });
  it("codifica i caratteri non ammessi in XML", () => {
    const ws = open(buildXlsx({ name: "x", rows: [[{ value: "a\u0001<b>\n_x0041_" }]] }))("xl/worksheets/sheet1.xml");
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
