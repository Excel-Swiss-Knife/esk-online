/** Avviso dopo un aggiornamento: ESK Neo si aggiorna da solo e altrimenti nessuno saprebbe che cosa è cambiato. */
import { hasNews } from "@esk/core";
import { BUILD } from "./build";
import { LAUNCHED } from "./links";
import { read, write } from "./store";

const KEY = "seenVersion";

/**
 * La pagina Novità racconta solo le versioni pubbliche. La BETA quindi non avvisa e, dato che condivide l'archivio con la
 * pubblica, non tocca nemmeno la versione vista: chi torna alla pubblica trova l'avviso, se nel frattempo è cambiata.
 */
const follows = BUILD.channel !== "beta";

const seenVersion = (): string | null => {
  const seen = read(KEY);
  return typeof seen === "string" ? seen : null;
};

export function markNewsSeen(): void {
  write(KEY, BUILD.version);
}

/** Da chiamare all'avvio: chi usa ESK Neo per la prima volta parte dalla versione che ha, senza avvisi. */
export function startNews(): void {
  if (follows && seenVersion() === null) markNewsSeen();
}

/** Prima del lancio la pagina Novità è chiusa al pubblico: l'avviso si vede solo nella DEV. */
export function isNewsDue(): boolean {
  const seen = seenVersion();
  return follows && (LAUNCHED || BUILD.channel !== "prod") && seen !== null && hasNews(BUILD.version, seen);
}
