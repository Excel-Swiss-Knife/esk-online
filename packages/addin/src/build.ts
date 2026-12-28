/** Dati fissati alla compilazione (vedi vite.config.ts e scripts/channels.mjs). */
declare const __ESK_BUILD__: {
  channel: "prod" | "beta" | "dev" | "local";
  version: string;
  /** Data di rilascio, "AAAA-MM-GG": quella dell'ultima modifica del ramo pubblicato. */
  date: string;
  /** Nome mostrato in Excel, per esempio "ESK Online BETA". */
  name: string;
  /** Indirizzo della BETA, che le altre versioni possono caricare al proprio posto (vedi channel.ts). */
  betaUrl: string;
  /** Nome del file .cmd pubblicato accanto alla pagina; vuoto nelle versioni BETA e locale. */
  installer: string;
};

export const BUILD = __ESK_BUILD__;
