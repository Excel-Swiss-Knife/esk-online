import { errorDetails } from "../errorReport";
import { t, type TextKey } from "../i18n";
import { isTool, type Notice, type ViewId } from "../store";

/** Errore previsto, con un messaggio per l'utente. */
export class ToolError extends Error {
  constructor(
    readonly key: TextKey,
    readonly params?: Record<string, string | number>,
  ) {
    super(key);
  }
}

/** Errori di Excel che dipendono dalla situazione e non dal programma. Tutti gli altri restano imprevisti. */
function expected(e: unknown): unknown {
  // Excel rifiuta ogni operazione mentre l'utente sta scrivendo in una cella
  return (e as { code?: unknown } | null)?.code === "InvalidOperationInCellEditMode" ? new ToolError("common.cellEditing") : e;
}

/** Messaggio di un errore, senza la frase introduttiva. */
export function errorMessage(error: unknown): string {
  const e = expected(error);
  if (e instanceof ToolError) return t(e.key, e.params);
  return e instanceof Error ? e.message : String(e);
}

/** Nome della schermata nei dettagli di un errore: mai quello di una Ricetta, che sceglie l'utente. */
export function placeName(view: ViewId): string {
  if (isTool(view)) return `${t(`tool.${view}`)} (${view})`;
  return view.startsWith("recipe") ? `${t("recipe.title")} (${view})` : view;
}

/** Che cosa dire all'utente. Gli errori previsti si spiegano da soli; gli altri hanno i dettagli da segnalare. */
export function explain(error: unknown, where: string): Notice {
  const e = expected(error);
  if (e instanceof ToolError) return { text: errorMessage(e) };
  return { text: t("common.error", { message: errorMessage(e) }), details: errorDetails(e, where) };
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
