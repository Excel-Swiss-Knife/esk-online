// Le versioni di ESK Online e il loro manifest. Ognuna ha id e nome propri.
// La DEV convive con le altre; la pubblica e la BETA usano lo stesso file nel catalogo di Excel, quindi installandone una si toglie l'altra.
//   prod   → sito pubblico, costruito dal ramo main
//   beta   → stesso sito, sottocartella /beta/, costruito dal ramo beta: accesso anticipato per chi ha donato
//   dev    → stesso sito, sottocartella /dev/, costruito dal ramo dev
//   local  → https://localhost:3000, per chi sviluppa
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

export const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const template = readFileSync(join(root, "manifest/manifest.template.xml"), "utf8");
export const version = JSON.parse(readFileSync(join(root, "package.json"), "utf8")).version;

// L'indirizzo pubblico si può cambiare con la variabile ESK_BASE_URL.
const site = (process.env.ESK_BASE_URL ?? "https://excel-swiss-knife.github.io/esk-online/").replace(/\/*$/, "/");

// Excel mostra un solo catalogo di tipo cartella condivisa: tutte le versioni usano questo e la cartella %LOCALAPPDATA%\ESK Online,
// ognuna con il proprio file. Il pulsante in ESK desktop usa gli stessi valori: non cambiarli.
const CATALOG_ID = "{B1E5C0A4-7D0B-4C55-9E0E-3A6F5D1C2E71}";
const OLD_DEV_CATALOG_ID = "{B1E5C0A4-7D0B-4C55-9E0E-3A6F5D1C2E72}"; // fino alla 0.6.1

export const CHANNELS = {
  prod: { baseUrl: site, id: "4969434b-5a1c-476f-90e1-fb490688dfd8", suffix: "", file: "manifest.xml", installer: "installa-esk-online.cmd" },
  beta: { baseUrl: `${site}beta/`, id: "4969434b-5a1c-476f-90e1-fb490688dfdb", suffix: " BETA", file: "manifest.xml", installer: "installa-esk-online-beta.cmd" },
  dev: { baseUrl: `${site}dev/`, id: "4969434b-5a1c-476f-90e1-fb490688dfda", suffix: " DEV", file: "manifest-dev.xml", installer: "installa-esk-online-dev.cmd" },
  local: { baseUrl: "https://localhost:3000/", id: "4969434b-5a1c-476f-90e1-fb490688dfd9", suffix: " (locale)" },
};

/** Versione da costruire: variabile ESK_CHANNEL, altrimenti quella pubblica. */
export function currentChannel() {
  const name = process.env.ESK_CHANNEL || "prod";
  if (!(name in CHANNELS)) throw new Error(`ESK_CHANNEL sconosciuto: ${name}`);
  return name;
}

export function renderManifest(name) {
  const c = CHANNELS[name];
  // Office vuole 4 numeri e il validatore Microsoft rifiuta le versioni sotto la 1.0: la 0.3.2 diventa 1.0.3.2
  return template
    .replace(/<!--[\s\S]*?-->\n/, "")
    .replaceAll("{{BASE_URL}}", c.baseUrl)
    .replaceAll("{{ID}}", c.id)
    .replaceAll("{{VERSION}}", `1.${version}`)
    .replaceAll("{{NAME_SUFFIX}}", c.suffix);
}

/** Installatore per Windows: solo ASCII, perché cmd.exe non legge l'UTF-8. */
export function renderInstaller(name) {
  const c = CHANNELS[name];
  const other = CHANNELS[name === "dev" ? "prod" : "dev"];
  // La versione che usa lo stesso file e viene quindi sostituita; la DEV non sostituisce nessuno
  const twin = { prod: CHANNELS.beta, beta: CHANNELS.prod }[name];
  const text = readFileSync(join(root, "installer/installa.template.cmd"), "utf8")
    .replaceAll("{{NAME}}", `ESK Online${c.suffix}`)
    .replaceAll("{{ID}}", c.id)
    .replaceAll("{{CATALOG_ID}}", CATALOG_ID)
    .replaceAll("{{OLD_DEV_CATALOG_ID}}", OLD_DEV_CATALOG_ID)
    .replaceAll("{{MANIFEST_FILE}}", c.file)
    .replaceAll("{{DEV_MANIFEST_FILE}}", CHANNELS.dev.file)
    .replaceAll("{{OTHER_NAME}}", `ESK Online${other.suffix}`)
    .replaceAll("{{OTHER_MANIFEST_FILE}}", other.file)
    .replaceAll("{{TWIN_NAME}}", twin ? `ESK Online${twin.suffix}` : "")
    .replaceAll("{{TWIN_ID}}", twin?.id ?? "")
    .replaceAll("{{MANIFEST_URL}}", `${c.baseUrl}manifest.xml`)
    .replaceAll("{{CHANNEL}}", name)
    .replaceAll("{{TAGLINE}}", c.suffix ? `Il coltellino svizzero per Excel -${c.suffix}` : "Il coltellino svizzero per Excel")
    .replaceAll("{{VERDE}}", "\x1b[32m") // colori ANSI della console
    .replaceAll("{{NERO}}", "\x1b[30m")
    .replace(/\r?\n/g, "\r\n"); // cmd.exe vuole CRLF
  if (/[^\x00-\x7f]/.test(text)) throw new Error("installa.template.cmd deve contenere solo caratteri ASCII");
  return text;
}
