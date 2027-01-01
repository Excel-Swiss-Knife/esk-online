import { describe, expect, it } from "vitest";
import { errorPlaces, summarizeError } from "../src/errorSummary";

const office = (over: object) => Object.assign(new Error("Il foglio 'Stipendi Rossi' esiste già."), { name: "RichApi.Error" }, over);

describe("summarizeError", () => {
  it("di un errore di Excel riporta codice e punto, non il messaggio", () => {
    const e = office({ code: "ItemAlreadyExists", debugInfo: { errorLocation: "Worksheet.name", statement: 'x.name = "Stipendi Rossi";' } });
    expect(summarizeError(e)).toBe("RichApi.Error ItemAlreadyExists (Worksheet.name)");
  });

  it("riporta solo la parte fissa dei messaggi noti", () => {
    expect(summarizeError(new TypeError("Cannot read properties of undefined (reading 'Rossi')"))).toBe("TypeError: Cannot read properties of undefined");
    expect(summarizeError(new TypeError("Rossi is not a function"))).toBe("TypeError: is not a function");
    expect(summarizeError(new Error("Minified React error #31; visit https://react.dev/errors/31?args[]=Rossi"))).toBe("Error: Minified React error #31");
  });

  it("tace i messaggi che non conosce, anche se citano una cella", () => {
    let e: unknown;
    try {
      JSON.parse("Rossi Mario");
    } catch (x) {
      e = x;
    }
    expect(summarizeError(e)).toBe("SyntaxError");
    expect(summarizeError(new TypeError("Cannot use 'in' operator to search for 'x' in Rossi"))).toBe("TypeError");
    expect(summarizeError(new TypeError("Cannot create property 'x' on string 'L'Aquila'"))).toBe("TypeError");
  });

  it("scarta codici e nomi fuori formato e ciò che non è un errore", () => {
    expect(summarizeError(office({ name: "Mario Rossi", code: "via Roma 1", debugInfo: { errorLocation: "Mario Rossi" } }))).toBe("Error");
    expect(summarizeError(office({ debugInfo: null }))).toBe("RichApi.Error");
    expect(summarizeError("Rossi")).toBe("string");
    expect(summarizeError(null)).toBe("object");
  });
});

describe("errorPlaces", () => {
  it("riporta solo i file del programma, senza il messaggio", () => {
    const e = new Error("Rossi /assets/Rossi.js:1:2");
    e.stack = `Error: ${e.message}\n    at f (https://app.eskneo.com/assets/main-Ab_1.js:12:345)\n    at https://appsforoffice.microsoft.com/lib/1/hosted/excel.js:1:2\n    at https://app.eskneo.com/assets/main-Ab_1.js:9:8`;
    expect(errorPlaces(e)).toEqual(["main-Ab_1.js:12:345", "main-Ab_1.js:9:8"]);
    expect(errorPlaces(e, 1)).toHaveLength(1);
    expect(errorPlaces("x")).toEqual([]);
  });
});
