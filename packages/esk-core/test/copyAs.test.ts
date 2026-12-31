import { describe, expect, it } from "vitest";
import { copyAs, uniqueKeys, type CopyAsOptions, type Grid } from "../src";

const o: CopyAsOptions = { format: "delimited", delimiter: ";", alwaysQuote: false, header: "first", displayed: false, rowSeparator: "-", columnSeparator: "|", padding: true };
const grid: Grid = {
  values: [["Nome", "Prezzo", "Data"], ["Vite; M8", 1.5, 46387], ['Dado "A"\nzincato', true, "#N/A"]],
  text: [["Nome", "Prezzo", "Data"], ["Vite; M8", "€ 1,50", "31/12/26"], ['Dado "A"\nzincato', "VERO", "#N/D"]],
  numberFormats: [["General", "General", "General"], ["General", "0.00", "dd/mm/yy"], ["General", "General", "General"]],
  errors: [[false, false, false], [false, false, false], [false, false, true]],
  decimalSeparator: ",",
};
const run = (x: Partial<CopyAsOptions>, g = grid, above?: Grid) => copyAs(g, { ...o, ...x }, above).text.split("\r\n");

describe("copia come", () => {
  it("testo delimitato", () => {
    expect(run({})).toEqual(["Nome;Prezzo;Data", '"Vite; M8";1,5;2026-12-31', '"Dado ""A""\nzincato";VERO;#N/D']);
    expect(run({ displayed: true })[1]).toBe('"Vite; M8";€ 1,50;31/12/26');
    expect(run({ delimiter: "\t", alwaysQuote: true })[0]).toBe('"Nome"\t"Prezzo"\t"Data"');
  });
  it("markdown", () => {
    expect(run({ format: "markdown" })).toEqual(["| Nome | Prezzo | Data |", "| --- | --- | --- |", "| Vite; M8 | 1,5 | 2026-12-31 |", '| Dado "A"<br>zincato | VERO | #N/D |']);
    expect(run({ format: "markdown", header: "none" }, { values: [["a|b\\"]] })).toEqual(["| col1 |", "| --- |", "| a\\|b\\\\ |"]);
  });
  it("JSON valido, con numeri, valori logici ed errori", () => {
    expect(JSON.parse(copyAs(grid, { ...o, format: "jsonObjects" }).text)).toEqual([
      { Nome: "Vite; M8", Prezzo: 1.5, Data: "2026-12-31" },
      { Nome: 'Dado "A"\nzincato', Prezzo: true, Data: null },
    ]);
    expect(JSON.parse(copyAs(grid, { ...o, format: "jsonArrays", displayed: true }).text)[1]).toEqual(["Vite; M8", "€ 1,50", "31/12/26"]);
    expect(JSON.parse(copyAs({ values: [["solo"]] }, { ...o, format: "jsonObjects" }).text)).toEqual([]);
    expect(uniqueKeys(["a", "a", "", "a_2"])).toEqual(["a", "a_2", "col3", "a_2_2"]);
  });
  it("intestazioni dalla riga sopra", () => {
    const g: Grid = { values: [[1, 2]] };
    expect(JSON.parse(copyAs(g, { ...o, format: "jsonObjects", header: "above" }, { values: [["x", "y"]] }).text)).toEqual([{ x: 1, y: 2 }]);
  });
  it("salta righe e colonne nascoste, ma tiene l'intestazione", () => {
    const g = { ...grid, hidden: (r: number, c: number) => r < 2 || c === 1 };
    expect(run({}, g)).toEqual(['"Dado ""A""\nzincato";#N/D']);
    expect(run({ format: "markdown" }, g)).toEqual(["| Nome | Data |", "| --- | --- |", '| Dado "A"<br>zincato | #N/D |']);
    expect(copyAs({ ...grid, hidden: () => true }, o)).toEqual({ text: "", rows: 0 });
  });
  it("ASCII con cornice e testi su più righe", () => {
    const g: Grid = { values: [["a", "lungo"], ["b\ncc", ""]] };
    expect(run({ format: "ascii" }, g)).toEqual(["--------------", "| a  | lungo |", "--------------", "| b  |       |", "| cc |       |", "--------------"]);
    expect(run({ format: "ascii", rowSeparator: "", columnSeparator: "", padding: false }, g)).toEqual(["a  lungo", "b", "cc"]);
  });
});
