/** Valore di una cella come lo restituisce Office.js in `Range.values`. Le celle vuote valgono "". */
export type CellValue = string | number | boolean;

/** Matrice di valori, righe × colonne, indici da 0. */
export type Matrix<T = CellValue> = T[][];

/** Una scrittura su una singola cella, con coordinate relative all'intervallo elaborato. */
export interface CellWrite {
  row: number;
  col: number;
  /** Valore da scrivere in `values`. */
  value?: CellValue;
  /** Formula da scrivere in `formulas` (ha la precedenza su value). */
  formula?: string;
  /** Formato numerico da applicare prima di scrivere il contenuto. */
  numberFormat?: string;
}

export function isEmpty(v: CellValue | null | undefined): boolean {
  return v === "" || v === null || v === undefined;
}
