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

/** Con la struttura della cartella protetta Excel non permette di aggiungere o eliminare fogli. */
export async function checkStructure(ctx: Excel.RequestContext): Promise<void> {
  ctx.workbook.protection.load("protected");
  await ctx.sync();
  if (ctx.workbook.protection.protected) throw new ToolError("common.structureProtected");
}
