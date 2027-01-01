/** Nomi di fogli e file (CleanString e SafeRenameSheet in VBA) e indirizzi con il nome del foglio. */

const MAX_SHEET_NAME = 31;
/** Excel riserva questi nomi al foglio delle revisioni. */
const RESERVED = new Set(["history", "cronologia"]);

export function cleanSheetName(s: string): string {
  const name = s
    // eslint-disable-next-line no-control-regex
    .replace(/[\\/?*:[\]\u0000-\u001f]/g, "_")
    .slice(0, MAX_SHEET_NAME)
    .trim()
    .replace(/^'|'$/g, "_");
  return RESERVED.has(name.toLowerCase()) ? `${name}_` : name || "_";
}

export function cleanFileName(s: string): string {
  const name = s
    // Windows ammette le parentesi quadre, ma Excel rifiuta di salvare un file che le ha nel nome
    // eslint-disable-next-line no-control-regex
    .replace(/[\\/?*:<>|"[\]\u0000-\u001f]/g, "_")
    .slice(0, 120)
    // Windows non accetta nomi che finiscono con un punto o uno spazio
    .replace(/^\s+|[\s.]+$/g, "");
  // Nomi di dispositivo di Windows: CON, AUX, COM1…
  return /^(con|prn|aux|nul|com\d|lpt\d)$/i.test(name) ? `${name}_` : name || "_";
}

/**
 * Rende unici i nomi, senza distinguere maiuscole e minuscole come fa Excel: il secondo "Roma"
 * diventa "Roma_001".
 * @param taken nomi già in uso
 */
export function uniqueNames(names: string[], taken: Iterable<string> = [], maxLength = Infinity): string[] {
  const used = new Set([...taken].map((n) => n.toLowerCase()));
  return names.map((name) => {
    let candidate = name;
    for (let i = 1; used.has(candidate.toLowerCase()); i++) {
      const suffix = `_${String(i).padStart(3, "0")}`;
      candidate = name.slice(0, maxLength - suffix.length) + suffix;
    }
    used.add(candidate.toLowerCase());
    return candidate;
  });
}

/** Nomi validi e unici per i nuovi fogli. */
export function planSheetNames(labels: string[], taken: Iterable<string>): string[] {
  return uniqueNames(labels.map(cleanSheetName), taken, MAX_SHEET_NAME);
}

/** Nome del foglio come si scrive in un riferimento: 'Vendite d''estate'. */
export function quoteSheetName(name: string): string {
  return `'${name.replaceAll("'", "''")}'`;
}

/** Separa "Foglio2!A1" o "'Vendite 2026'!A1:B5" in foglio e indirizzo. */
export function splitAddress(address: string): { sheet?: string; address: string } {
  const s = address.trim().replace(/^=/, "");
  const i = s.lastIndexOf("!");
  if (i < 0) return { address: s };
  const raw = s.slice(0, i);
  const sheet = /^'.*'$/.test(raw) ? raw.slice(1, -1).replaceAll("''", "'") : raw;
  return { sheet, address: s.slice(i + 1) };
}
