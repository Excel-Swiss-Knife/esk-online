/** Indirizzi del progetto, gli stessi di ESK desktop e del sito. */
export const LINKS = {
  website: "https://www.excelswissknife.com",
  donate: "https://www.excelswissknife.com/donate/",
  contacts: "https://www.excelswissknife.com/contatti/",
  youtube: "https://www.youtube.com/c/excelswissknife",
  facebook: "https://www.facebook.com/excelswissknife",
  instagram: "https://www.instagram.com/excelswissknife",
  linkedin: "https://www.linkedin.com/company/42119340",
  github: "https://github.com/Excel-Swiss-Knife/excelswissknife",
} as const;

export const EMAIL = "info@excelswissknife.com";

/** Su Excel desktop apre il browser dell'utente; su Excel web questa API non c'è e basta una nuova scheda. */
export const hasBrowserWindow = () => Office.context.requirements.isSetSupported("OpenBrowserWindowApi", "1.1");
