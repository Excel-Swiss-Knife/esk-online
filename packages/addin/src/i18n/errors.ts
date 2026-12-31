import en from "./errors.en.json";
import it from "./errors.it.json";
import { getLanguage, type Language } from "./language";

const texts: Record<Language, Record<keyof typeof it, string>> = { it, en };

/** Come t(), ma solo per i testi degli errori: non carica tutti gli altri. */
export const errorText = (key: keyof typeof it): string => texts[getLanguage()][key];
