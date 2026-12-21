import it from "./it.json";

/**
 * Tutti i testi dell'interfaccia stanno in un file JSON per lingua. Per aggiungere l'inglese
 * basta creare en.json con le stesse chiavi e sceglierlo in base a Office.context.displayLanguage.
 */
export type TextKey = keyof typeof it;

const dictionaries: Record<string, Record<TextKey, string>> = { it };
let current: Record<TextKey, string> = it;

export function setLanguage(lang: string): void {
  current = dictionaries[lang.slice(0, 2).toLowerCase()] ?? it;
}

export function t(key: TextKey, params?: Record<string, string | number>): string {
  const s = current[key] ?? key;
  return params ? s.replace(/\{(\w+)\}/g, (_, k) => String(params[k] ?? `{${k}}`)) : s;
}
