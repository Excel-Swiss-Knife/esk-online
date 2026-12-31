import { read, write } from "../store";

/**
 * Lingua del riquadro, separata dai testi: serve anche alla schermata di errore (crash.ts), che deve funzionare
 * quando il resto del programma non si è caricato.
 */
export type Language = "it" | "en";

let current: Language | null = null;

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
  if (inExcel) return setLanguage(chosenLanguage() ?? languageOf(window.Office?.context?.displayLanguage || navigator.language));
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

/** Se nessuno l'ha ancora stabilita vale quella di Excel. */
export function getLanguage(): Language {
  if (!current) startLanguage(true);
  return current!;
}
