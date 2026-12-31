import { read, write } from "../store";
import en from "./en.json";
import it from "./it.json";

/**
 * Tutti i testi dell'interfaccia stanno in un file JSON per lingua, con le stesse chiavi: se in uno ne manca una
 * il controllo dei tipi fallisce. I termini inglesi sono quelli di ESK desktop, dove esistono.
 */
export type TextKey = keyof typeof it;
export type Language = "it" | "en";

const dictionaries: Record<Language, Record<TextKey, string>> = { it, en };
let current: Language = "it";

const isLanguage = (v: unknown): v is Language => v === "it" || v === "en";

/** Lingua scelta dall'utente nelle Informazioni; null = quella di Excel. */
export function chosenLanguage(): Language | null {
  const saved = read("language");
  return isLanguage(saved) ? saved : null;
}

/** Italiano per chi usa Excel (o il browser) in italiano, inglese per tutti gli altri. */
const languageOf = (locale: string): Language => (/^it\b/i.test(locale) ? "it" : "en");

function setLanguage(lang: Language): void {
  current = lang;
  document.documentElement.lang = lang;
}

/** Da chiamare prima di mostrare qualsiasi testo. */
export function startLanguage(inExcel: boolean): void {
  if (inExcel) return setLanguage(chosenLanguage() ?? languageOf(Office.context.displayLanguage || navigator.language));
  // Pagina di installazione: il sito può aprirla già nella lingua giusta con ?lang=en
  const asked = new URLSearchParams(location.search).get("lang");
  setLanguage(languageOf(asked || navigator.language));
}

const listeners = new Set<() => void>();

export function subscribeLanguage(l: () => void): () => void {
  listeners.add(l);
  return () => listeners.delete(l);
}

export function chooseLanguage(lang: Language | null): void {
  write("language", lang);
  startLanguage(true);
  listeners.forEach((l) => l());
}

export const getLanguage = () => current;

/**
 * Se proporre la virgola come separatore dei decimali (e quindi il punto per le migliaia e il punto e virgola nei .csv).
 * In inglese dipende dalle impostazioni internazionali di Office: un Excel in inglese può essere usato in Italia.
 */
export function usesDecimalComma(): boolean {
  if (current === "it") return true;
  return (1.5).toLocaleString(Office.context.contentLanguage || "en-US").charAt(1) === ",";
}

export function t(key: TextKey, params?: Record<string, string | number>): string {
  const s = dictionaries[current][key] ?? key;
  return params ? s.replace(/\{(\w+)\}/g, (_, k) => String(params[k] ?? `{${k}}`)) : s;
}
