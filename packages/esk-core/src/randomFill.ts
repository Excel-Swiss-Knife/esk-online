/** Riempi con numeri casuali (RandomFill in VBA). */
import type { Matrix } from "./types";

export interface RandomFillOptions {
  min: number;
  max: number;
  decimals: number;
  /** Senza duplicati in tutto l'intervallo o su ciascuna riga. */
  unique: "none" | "all" | "row";
}

/** Il primo e l'ultimo numero possibile, contati in unità dell'ultima cifra decimale. */
function bounds(o: RandomFillOptions): { first: number; count: number } {
  const k = 10 ** o.decimals;
  // I 9 decimali evitano che 0,3 × 10 (3,0000000000000004) salti un numero
  const first = Math.ceil(Number((o.min * k).toFixed(9)));
  return { first, count: Math.floor(Number((o.max * k).toFixed(9))) - first + 1 };
}

/** Quanti numeri diversi si possono estrarre; 0 se minimo e massimo non sono validi. */
export function randomFillChoices(o: RandomFillOptions): number {
  const { count } = bounds(o);
  return Number.isFinite(count) ? Math.max(0, count) : 0;
}

/** Estrae senza ripetizioni: ricorda solo le posizioni scambiate, quindi va bene anche con miliardi di numeri. */
function drawer(count: number, rnd: () => number): () => number {
  const swapped = new Map<number, number>();
  let left = count;
  return () => {
    const i = Math.floor(rnd() * left);
    left--;
    const picked = swapped.get(i) ?? i;
    swapped.set(i, swapped.get(left) ?? left);
    return picked;
  };
}

export function randomFill(rows: number, cols: number, o: RandomFillOptions, rnd: () => number = Math.random): Matrix<number> {
  const { first, count } = bounds(o);
  let draw = o.unique === "none" ? () => Math.floor(rnd() * count) : drawer(count, rnd);
  return Array.from({ length: rows }, () => {
    if (o.unique === "row") draw = drawer(count, rnd);
    return Array.from({ length: cols }, () => Number(((first + draw()) / 10 ** o.decimals).toFixed(o.decimals)));
  });
}
