/**
 * Comandi del ribbon. Con il runtime condiviso, i pulsanti eseguono queste funzioni nella
 * stessa pagina del task pane: cambiano la schermata attiva e aprono il riquadro.
 * Nel manifest: openHome per l'elenco completo e openCategory + categoria (openCategoryText…).
 * "open" + id dello strumento (openTrim…) serve a chi ha ancora la barra con i menu, fino alla 0.4.0: non toglierli.
 * openWebsite apre il sito, senza riquadro.
 * Il menu del clic destro usa gli stessi comandi, più le azioni immediate (quickUpper…).
 */
import { QUICK_ACTIONS, runQuickAction } from "./excel/quickActions";
import { t } from "./i18n";
import { LINKS, openSite } from "./links";
import { setView, type ViewId } from "./store";
import { CATEGORIES, TOOLS } from "./ui/registry";

function openView(view: ViewId, notice: string | null = null) {
  return async (event: Office.AddinCommands.Event) => {
    setView(view, notice);
    try {
      await Office.addin.showAsTaskpane();
    } finally {
      event.completed();
    }
  };
}

/** Pulsante "Sito web" della barra. Se il browser blocca la nuova scheda si apre il riquadro, che ha il collegamento. */
async function openWebsite(event: Office.AddinCommands.Event) {
  if (openSite(LINKS.website)) event.completed();
  else await openView("home", t("app.website.blocked"))(event);
}

const capitalize = (s: string) => s[0].toUpperCase() + s.slice(1);

export function registerCommands(): void {
  for (const v of ["home", ...TOOLS.map((x) => x.id)] as const) Office.actions.associate(`open${capitalize(v)}`, openView(v));
  for (const c of CATEGORIES) Office.actions.associate(`openCategory${capitalize(c)}`, openView(`category-${c}`));
  Office.actions.associate("openWebsite", openWebsite);
  for (const a of QUICK_ACTIONS) {
    Office.actions.associate(a.name, (event: Office.AddinCommands.Event) => runQuickAction(a).finally(() => event.completed()));
  }
}
