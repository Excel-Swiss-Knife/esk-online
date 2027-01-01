import en from "./en.json";
import errorsEn from "./errors.en.json";
import errorsIt from "./errors.it.json";
import it from "./it.json";
import { getLanguage, type Language } from "./language";

export * from "./language";

/**
 * Tutti i testi dell'interfaccia stanno in un file JSON per lingua, con le stesse chiavi: se in uno ne manca una
 * il controllo dei tipi fallisce. I testi degli errori hanno file propri perché servono anche a crash.ts. I termini inglesi sono quelli di ESK desktop, dove esistono.
 */
export type TextKey = keyof typeof it | keyof typeof errorsIt;

const dictionaries: Record<Language, Record<TextKey, string>> = { it: { ...it, ...errorsIt }, en: { ...en, ...errorsEn } };
/**
 * Se proporre la virgola come separatore dei decimali (e quindi il punto per le migliaia e il punto e virgola nei .csv).
 * In inglese dipende dalle impostazioni internazionali di Office: un Excel in inglese può essere usato in Italia.
 */
export function usesDecimalComma(): boolean {
  if (getLanguage() === "it") return true;
  return (1.5).toLocaleString(Office.context.contentLanguage || "en-US").charAt(1) === ",";
}

export function t(key: TextKey, params?: Record<string, string | number>): string {
  const s = dictionaries[getLanguage()][key] ?? key;
  return params ? s.replace(/\{(\w+)\}/g, (_, k) => String(params[k] ?? `{${k}}`)) : s;
}
