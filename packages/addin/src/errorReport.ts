// Non da "@esk/core": il primo file del programma si porterebbe dietro tutti gli strumenti
import { errorPlaces, summarizeError } from "@esk/core/src/errorSummary";
import { BUILD } from "./build";
import { errorText } from "./i18n/errors";

/** Per esempio "OfficeOnline 16.0.18526.41002, ExcelApi 1.20". */
function excelVersion(): string {
  const parts: string[] = [];
  try {
    const d = Office.context.diagnostics;
    if (d) parts.push(`${d.platform} ${d.version}`);
    for (let n = 40; n > 0; n--) {
      if (!Office.context.requirements.isSetSupported("ExcelApi", `1.${n}`)) continue;
      parts.push(`ExcelApi 1.${n}`);
      break;
    }
  } catch {
    // Office.js può essere proprio ciò che non funziona
  }
  return parts.join(", ") || "?";
}

/**
 * Testo da copiare per segnalare un errore imprevisto. Non deve contenere dati del foglio (vedi errorSummary.ts) e
 * non parte mai da solo: è l'utente a copiarlo e a inviarlo.
 * @param where strumento in uso, senza nomi scelti dall'utente
 */
export function errorDetails(e: unknown, where?: string): string {
  const places = errorPlaces(e);
  return [
    `${BUILD.name} ${BUILD.version} (${BUILD.date})`,
    where && `${errorText("error.where")}: ${where}`,
    `Excel: ${excelVersion()}`,
    `${errorText("error.error")}: ${summarizeError(e)}`,
    places.length && `${errorText("error.code")}: ${places.join(" < ")}`,
  ]
    .filter(Boolean)
    .join("\n");
}
