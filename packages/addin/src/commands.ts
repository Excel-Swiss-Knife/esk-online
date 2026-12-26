/**
 * Comandi del ribbon. Con il runtime condiviso, i pulsanti eseguono queste funzioni nella
 * stessa pagina del task pane: cambiano la schermata attiva e aprono il riquadro.
 * Nel manifest: openHome per l'elenco completo e openCategory + categoria (openCategoryText…).
 * "open" + id dello strumento (openTrim…) serve a chi ha ancora la barra con i menu, fino alla 0.4.0: non toglierli.
 * Il menu del clic destro usa gli stessi comandi, più le azioni immediate (quickUpper…).
 */
import { QUICK_ACTIONS, runQuickAction } from "./excel/quickActions";
import { setView, type ViewId } from "./store";
import { CATEGORIES, TOOLS } from "./ui/registry";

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

const capitalize = (s: string) => s[0].toUpperCase() + s.slice(1);

export function registerCommands(): void {
  for (const v of ["home", ...TOOLS.map((x) => x.id)] as const) Office.actions.associate(`open${capitalize(v)}`, openView(v));
  for (const c of CATEGORIES) Office.actions.associate(`openCategory${capitalize(c)}`, openView(`category-${c}`));
  for (const a of QUICK_ACTIONS) {
    Office.actions.associate(a.name, (event: Office.AddinCommands.Event) => runQuickAction(a).finally(() => event.completed()));
  }
}
