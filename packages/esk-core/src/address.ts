/** Lettera di colonna da indice (0 → A, 25 → Z, 26 → AA). */
export function columnLetter(index: number): string {
  let n = index + 1;
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Indice di colonna da lettera (A → 0). */
export function columnIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** Raggruppa le scritture per riga in blocchi di colonne contigue, per ridurre le chiamate a Excel. */
export function groupRuns<T extends { row: number; col: number }>(items: T[]): T[][] {
  const sorted = [...items].sort((a, b) => a.row - b.row || a.col - b.col);
  const runs: T[][] = [];
  for (const it of sorted) {
    const run = runs[runs.length - 1];
    const last = run?.[run.length - 1];
    if (last && last.row === it.row && last.col + 1 === it.col) run.push(it);
    else runs.push([it]);
  }
  return runs;
}
