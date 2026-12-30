import { getLanguage } from "./i18n";

const site = (path: string) => `https://www.excelswissknife.com/${getLanguage() === "it" ? "" : "en/"}${path}`;

/**
 * Sito da citare nei testi generati, che l'utente conserva: è già quello nuovo. I collegamenti qui sotto passano a eskneo.com
 * solo al lancio, perché fino ad allora non è aperto al pubblico.
 */
export const SITE_NAME = "www.eskneo.com";

/** Indirizzi del progetto, gli stessi di ESK desktop. Il sito ha la versione inglese in /en/, con gli stessi nomi di pagina. */
export const LINKS = {
  get website() {
    return site("");
  },
  get donate() {
    return site("donate/");
  },
  get contacts() {
    return site("contatti/");
  },
  license: "https://www.gnu.org/licenses/gpl-3.0.html",
};

/** Su Excel desktop apre il browser dell'utente; su Excel web questa API non c'è e basta una nuova scheda. */
export const hasBrowserWindow = () => Office.context.requirements.isSetSupported("OpenBrowserWindowApi", "1.1");

/**
 * Apre un sito da un pulsante della barra di Excel. Restituisce false se il browser ha bloccato la nuova scheda:
 * su Excel web il clic avviene fuori dalla pagina di ESK Neo e può non contare come gesto dell'utente.
 */
export function openSite(url: string): boolean {
  if (hasBrowserWindow()) {
    Office.context.ui.openBrowserWindow(url);
    return true;
  }
  // Senza "noopener", con cui il risultato è sempre null
  const tab = window.open(url, "_blank");
  if (!tab) return false;
  tab.opener = null;
  return true;
}
