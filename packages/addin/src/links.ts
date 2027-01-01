import { BUILD } from "./build";
import { getLanguage } from "./i18n/language";

/**
 * Da mettere a true il giorno del lancio, quando eskneo.com è aperto a tutti: i collegamenti passano al sito nuovo
 * e nelle Informazioni compare l'iscrizione alle novità. Non tocca il manifest, quindi arriva a tutti senza reinstallare.
 */
export const LAUNCHED: boolean = false;

/** Sito da citare nei testi generati, che l'utente conserva: è già quello nuovo. */
export const SITE_NAME = "www.eskneo.com";

const site = (path: string) => `https://${LAUNCHED ? SITE_NAME : "www.excelswissknife.com"}/${getLanguage() === "it" ? "" : "en/"}${path}`;

/** Indirizzi del progetto. Il sito ha la versione inglese in /en/, con gli stessi nomi di pagina. */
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
  get newsletter() {
    return site("iscriviti/");
  },
  /** Solo sul sito nuovo: su quello vecchio questa pagina non esiste. */
  get news() {
    return `https://${SITE_NAME}/${getLanguage() === "it" ? "" : "en/"}novita/`;
  },
  license: "https://www.gnu.org/licenses/gpl-3.0.html",
  licenseException: source("blob", "LICENSE-EXCEPTION.md"),
  source: source("tree"),
  /** Generato dalla compilazione. La BETA gira nella pagina della versione installata, ma ha i suoi componenti. */
  get thirdParty() {
    return new URL("third-party-licenses.txt", BUILD.channel === "beta" ? BUILD.betaUrl : document.baseURI).href;
  },
};

/** Il codice su GitHub, nel ramo da cui nasce la versione in uso: la GPL chiede i sorgenti corrispondenti al programma. */
function source(kind: "tree" | "blob", path = "") {
  const branch = BUILD.channel === "beta" || BUILD.channel === "dev" ? BUILD.channel : "main";
  return `https://github.com/Excel-Swiss-Knife/esk-online/${kind}/${branch}/${path}`;
}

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
