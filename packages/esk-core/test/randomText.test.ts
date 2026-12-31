import { describe, expect, it } from "vitest";
import { randomText, randomTextProblem, seededRandom, type RandomTextOptions } from "../src";

const o: RandomTextOptions = { kind: "chars", sets: ["upper", "digits"], minWords: 1, maxWords: 3, minChars: 3, maxChars: 5, parts: "firstLast", gender: "both", names: "it", minLorem: 20, maxLorem: 60, startLorem: false };

describe("testo casuale", () => {
  it("caratteri: parole e lunghezze nei limiti, solo i gruppi scelti", () => {
    const all = randomText(300, 2, o, seededRandom(1)).flat();
    for (const x of all) expect(x).toMatch(/^[A-Z0-9]{3,5}( [A-Z0-9]{3,5}){0,2}$/);
    expect(new Set(all.map((x) => x.split(" ").length)).size).toBe(3);
  });
  it("nomi: parti, genere e lingua", () => {
    expect(randomText(50, 1, { ...o, kind: "names" }, seededRandom(1)).flat().every((x) => x.includes(" "))).toBe(true);
    const en = randomText(400, 1, { ...o, kind: "names", names: "en", parts: "first", gender: "female" }, seededRandom(1)).flat();
    expect(en).toContain("Mary");
    expect(en).not.toContain("John");
  });
  it("lorem ipsum: lunghezza nei limiti, anche oltre il testo di partenza", () => {
    for (const [minLorem, maxLorem] of [[20, 60], [1, 1], [5, 5], [200, 400], [12000, 13000]]) {
      for (const x of randomText(200, 1, { ...o, kind: "lorem", minLorem, maxLorem }, seededRandom(2)).flat()) {
        expect(x.length).toBeLessThanOrEqual(maxLorem);
        // Uno spazio finale si toglie
        expect(x.length).toBeGreaterThanOrEqual(minLorem - 1);
      }
    }
    expect(randomText(20, 1, { ...o, kind: "lorem", startLorem: true }).flat().every((x) => x.startsWith("Lorem ipsum"))).toBe(true);
  });
  it("le prime righe sono quelle dell'anteprima", () => {
    for (const kind of ["chars", "names", "lorem"] as const) {
      expect(randomText(200, 3, { ...o, kind }, seededRandom(3)).slice(0, 50)).toEqual(randomText(50, 3, { ...o, kind }, seededRandom(3)));
    }
  });
  it("impostazioni senza risultato", () => {
    expect(randomTextProblem({ ...o, sets: [] })).toBe("sets");
    expect(randomTextProblem({ ...o, minChars: 9 })).toBe("limits");
    expect(randomTextProblem({ ...o, kind: "names", sets: [] })).toBeUndefined();
  });
});
