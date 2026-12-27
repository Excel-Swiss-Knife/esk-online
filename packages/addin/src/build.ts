/** Dati fissati alla compilazione (vedi vite.config.ts e scripts/channels.mjs). */
declare const __ESK_BUILD__: {
  channel: "prod" | "beta" | "dev" | "local";
  version: string;
  /** Nome mostrato in Excel, per esempio "ESK Online BETA". */
  name: string;
  /** Nome del file .cmd pubblicato accanto alla pagina; vuoto nella versione locale. */
  installer: string;
};

export const BUILD = __ESK_BUILD__;
