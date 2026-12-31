/**
 * Ciò che di un errore imprevisto si può mettere in una segnalazione. Il messaggio completo può citare i dati del
 * foglio (il nome di un foglio, il contenuto di una cella), quindi non si riporta: restano il tipo, il codice di Excel,
 * i messaggi del browser riconosciuti qui sotto e il punto del programma.
 */

/** Parti fisse di messaggi noti: si riporta solo ciò che corrisponde, mai il resto della frase. */
const KNOWN_MESSAGES = [
  /^Cannot (?:read|set) propert(?:y|ies) of (?:undefined|null)/,
  /^(?:undefined|null) is not an object/,
  /is not a function/,
  /is not iterable/,
  /is not defined/,
  /^Minified React error #\d+/,
  /^Maximum call stack size exceeded/,
  /^Invalid (?:array|string) length/,
  /^Failed to fetch dynamically imported module/,
  /^Failed to fetch/,
];

const text = (v: unknown, valid: RegExp) => (typeof v === "string" && valid.test(v) ? v : "");

/** Per esempio "RichApi.Error InvalidArgument (Range.values)" o "TypeError: Cannot read properties of undefined". */
export function summarizeError(e: unknown): string {
  if (typeof e !== "object" || e === null) return typeof e;
  const { name, message, code, debugInfo } = e as { name?: unknown; message?: unknown; code?: unknown; debugInfo?: { errorLocation?: unknown } | null };
  const type = text(name, /^[A-Za-z][\w.]{0,40}$/) || "Error";
  const excelCode = text(code, /^[A-Za-z]{1,60}$/);
  const location = text(debugInfo?.errorLocation, /^[A-Za-z][\w.]{0,80}$/);
  const known = typeof message === "string" ? KNOWN_MESSAGES.map((x) => x.exec(message)?.[0]).find(Boolean) : undefined;
  return `${type}${excelCode && ` ${excelCode}`}${location && ` (${location})`}${known ? `: ${known}` : ""}`;
}

/** Punti del programma da cui è passato l'errore, come "main-Ab12.js:1:2345": solo i nostri file, il più vicino per primo. */
export function errorPlaces(e: unknown, max = 5): string[] {
  const stack = e instanceof Error ? e.stack : undefined;
  if (typeof stack !== "string") return [];
  // In Chrome lo stack comincia con il messaggio
  return [...stack.replace((e as Error).message, "").matchAll(/\/assets\/([\w-]+\.js):(\d+):(\d+)/g)].slice(0, max).map((m) => `${m[1]}:${m[2]}:${m[3]}`);
}
