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
  /** Nomi dei file .cmd pubblicati accanto alla pagina, uno per lingua; mancano nelle versioni BETA e locale. */
  installers?: Record<"it" | "en", string>;
};

export const BUILD = __ESK_BUILD__;
