/**
 * Comandi del ribbon. Con il runtime condiviso, i pulsanti eseguono queste funzioni nella
 * stessa pagina del task pane: cambiano la schermata attiva e aprono il riquadro.
 * Nel manifest: openHome per l'elenco completo e openCategory + categoria (openCategoryText…).
 * "open" + id dello strumento (openTrim…) serve a chi ha ancora la barra con i menu, fino alla 0.4.0: non toglierli.
 * openFavorites e openRoutines aprono i preferiti e le Routine (nel codice: recipes).
 * openWebsite e openDonate aprono il sito nel browser, senza riquadro; openInfo mostra le informazioni sul programma.
 * Il menu del clic destro usa gli stessi comandi, più le azioni immediate (quickUpper…).
 * I clic arrivati prima di registerCommands li tiene da parte lo script di index.html.
 */
import { QUICK_ACTIONS, runQuickAction } from "./excel/quickActions";
import { t } from "./i18n";
import { LINKS, openSite } from "./links";
import { getRecording } from "./recording";
import { thankReminder } from "./reminder";
import { setView, type Notice, type ViewId } from "./store";
import { CATEGORIES, TOOLS } from "./ui/registry";

function openView(view: ViewId, notice: Notice | null = null) {
  return async (event: Office.AddinCommands.Event) => {
    setView(view, notice);
    try {
      await Office.addin.showAsTaskpane();
    } finally {
      event.completed();
    }
  };
}

/** Pulsanti della barra che aprono un sito. Se il browser blocca la nuova scheda si aprono le informazioni, che hanno gli stessi collegamenti. */
function openLink(page: "website" | "donate", onOpen?: () => void) {
  return async (event: Office.AddinCommands.Event) => {
    if (!openSite(LINKS[page])) return openView("info", { text: t("app.blocked") })(event);
    onOpen?.();
    event.completed();
  };
}

const capitalize = (s: string) => s[0].toUpperCase() + s.slice(1);

export function registerCommands(): void {
  for (const v of ["home", ...TOOLS.map((x) => x.id)] as const) Office.actions.associate(`open${capitalize(v)}`, openView(v));
  for (const c of CATEGORIES) Office.actions.associate(`openCategory${capitalize(c)}`, openView(`category-${c}`));
  Office.actions.associate("openFavorites", openView("favorites"));
  // Mentre si registra una Ricetta servono gli strumenti, non l'elenco delle Ricette
  Office.actions.associate("openRoutines", (event: Office.AddinCommands.Event) => openView(getRecording() ? "home" : "recipes")(event));
  Office.actions.associate("openInfo", openView("info"));
  Office.actions.associate("openWebsite", openLink("website"));
  Office.actions.associate("openDonate", openLink("donate", thankReminder));
  for (const a of QUICK_ACTIONS) {
    Office.actions.associate(a.name, (event: Office.AddinCommands.Event) => runQuickAction(a).finally(() => event.completed()));
  }
}
