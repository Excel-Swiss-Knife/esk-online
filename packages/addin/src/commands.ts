/**
 * Comandi del ribbon. Con il runtime condiviso, i pulsanti eseguono queste funzioni nella
 * stessa pagina del task pane: cambiano la schermata attiva e aprono il riquadro.
 * Il nome nel manifest è "open" + id dello strumento (openTrim, openJoinRows…) e openHome per l'elenco.
 */
import { setView, type ViewId } from "./store";
import { TOOLS } from "./ui/registry";

function openView(view: ViewId) {
  return async (event: Office.AddinCommands.Event) => {
    setView(view);
    try {
      await Office.addin.showAsTaskpane();
    } finally {
      event.completed();
    }
  };
}

export function registerCommands(): void {
  const views: ViewId[] = ["home", ...TOOLS.map((x) => x.id)];
  for (const v of views) Office.actions.associate(`open${v[0].toUpperCase()}${v.slice(1)}`, openView(v));
}
