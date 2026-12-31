import { describe, expect, it } from "vitest";
import { hasNews } from "../src";

describe("avviso delle novità", () => {
  it("avvisa quando cambia il primo o il secondo numero", () => {
    expect(hasNews("1.1.0", "1.0.0")).toBe(true);
    expect(hasNews("1.1.2", "1.0.5")).toBe(true);
    expect(hasNews("2.0.0", "1.9.0")).toBe(true);
    expect(hasNews("1.10.0", "1.9.0")).toBe(true);
  });

  it("tace per le correzioni, la stessa versione e il ritorno a una precedente", () => {
    expect(hasNews("1.0.1", "1.0.0")).toBe(false);
    expect(hasNews("1.1.0", "1.1.0")).toBe(false);
    expect(hasNews("1.0.9", "1.1.0")).toBe(false);
    expect(hasNews("1.5.0", "2.0.0")).toBe(false);
  });
});
