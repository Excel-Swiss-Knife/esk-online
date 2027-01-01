import { BUILD } from "./build";

/**
 * La BETA non è un componente a parte: Excel conserva i componenti già aggiunti e resterebbero due schede.
 * La versione installata (pubblica o DEV) all'avvio controlla una scelta salvata sul dispositivo e, se serve,
 * carica il programma pubblicato in /beta/ al posto del proprio. La scheda di Excel resta la stessa.
 */
declare global {
  interface Window {
    /** Chiave della scelta, scritta dalla versione installata: la BETA la usa per tornare indietro. */
    eskChannelKey?: string;
  }
}

/** SHA-256 dei codici validi, scritti in maiuscolo e senza spazi né trattini. Il repository è pubblico: qui non va messo il codice. */
const CODE_HASHES = ["438545af362325baa9fde4f96d7feb6b9a3d45f98a92957e76ee03aa94fd311e"];

const canSwitch = BUILD.channel === "prod" || BUILD.channel === "dev";

export function ownKey(): string {
  return BUILD.channel === "dev" ? "esk-dev.channel" : "esk.channel";
}

export function wantsBeta(): boolean {
  try {
    return canSwitch && localStorage.getItem(ownKey()) === "beta";
  } catch {
    return false;
  }
}

/** Nome fisso, scritto da vite.config.ts. Il parametro evita una copia vecchia rimasta nella memoria del browser. */
export const betaProgram = () => `${BUILD.betaUrl}app.js?t=${Date.now()}`;

export async function isBetaCode(text: string): Promise<boolean> {
  const code = text.toUpperCase().replace(/[\s-]/g, "");
  if (!canSwitch || code.length < 6) return false;
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(code));
  const hex = [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, "0")).join("");
  return CODE_HASHES.includes(hex);
}

/** Passa alla BETA. Se non è raggiungibile, o la scelta non si può salvare, segnala un errore e non cambia nulla. */
export async function enterBeta(): Promise<void> {
  const answer = await fetch(betaProgram(), { cache: "no-store" });
  if (!answer.ok) throw new Error(`BETA non raggiungibile: ${answer.status}`);
  localStorage.setItem(ownKey(), "beta");
  location.reload();
}

export const canLeaveBeta = () => BUILD.channel === "beta" && !!window.eskChannelKey;

export function leaveBeta(): void {
  localStorage.removeItem(window.eskChannelKey!);
  location.reload();
}
