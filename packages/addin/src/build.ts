/** Dati fissati alla compilazione (vedi vite.config.ts e scripts/channels.mjs). */
declare const __ESK_BUILD__: {
  channel: "prod" | "dev" | "local";
  version: string;
  /** Impronta del manifest pubblicato insieme a questa pagina. */
  revision: string;
  site: string;
  /** Nome del file .cmd pubblicato accanto alla pagina; vuoto nella versione locale. */
  installer: string;
};

export const BUILD = __ESK_BUILD__;

/**
 * Il manifest installato apre il riquadro con ?m=<impronta>. Se è diversa da quella pubblicata, i menu installati
 * sono superati. I manifest fino alla 0.3.1 non hanno l'impronta: anche quelli vanno aggiornati.
 */
export function menusOutdated(search: string): boolean {
  return BUILD.channel !== "local" && new URLSearchParams(search).get("m") !== BUILD.revision;
}
