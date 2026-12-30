import type { TextKey } from "../i18n";

/** Errore previsto, con un messaggio per l'utente. */
export class ToolError extends Error {
  constructor(
    readonly key: TextKey,
    readonly params?: Record<string, string | number>,
  ) {
    super(key);
  }
}

/**
 * Come aprire il contesto di Excel. Di norma ogni strumento ne apre uno suo; una Ricetta passa lo stesso a tutti
 * i passaggi, così Excel li annulla insieme.
 */
export type Runner = <T>(batch: (ctx: Excel.RequestContext) => Promise<T>) => Promise<T>;
export const ownContext: Runner = (batch) => Excel.run(batch);

/** Con la struttura della cartella protetta Excel non permette di aggiungere o eliminare fogli. */
export async function checkStructure(ctx: Excel.RequestContext): Promise<void> {
  ctx.workbook.protection.load("protected");
  await ctx.sync();
  if (ctx.workbook.protection.protected) throw new ToolError("common.structureProtected");
}
