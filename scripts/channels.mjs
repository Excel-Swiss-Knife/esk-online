// Le versioni di ESK Neo e il loro manifest. Pubblica e DEV hanno id e nome propri, così convivono in Excel.
// La BETA non si installa: chi ha il codice la attiva dalla versione che ha già (vedi packages/addin/src/channel.ts).
//   prod   → sito pubblico, costruito dal ramo main
//   beta   → stesso sito, sottocartella /beta/, costruito dal ramo beta: accesso anticipato per chi ha donato
//   dev    → stesso sito, sottocartella /dev/, costruito dal ramo dev
//   local  → https://localhost:3000, per chi sviluppa
import { execFileSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

export const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const template = readFileSync(join(root, "manifest/manifest.template.xml"), "utf8");
export const version = JSON.parse(readFileSync(join(root, "package.json"), "utf8")).version;

/** Data di rilascio (AAAA-MM-GG): quella dell'ultimo commit, che su main è il rilascio. Senza git, oggi. */
export function releaseDate() {
  try {
    return execFileSync("git", ["log", "-1", "--format=%cs"], { cwd: root, encoding: "utf8" }).trim();
  } catch {
    return new Date().toISOString().slice(0, 10);
  }
}

export const NAME = "ESK Neo";

// L'indirizzo pubblico si può cambiare con la variabile ESK_BASE_URL.
const site = (process.env.ESK_BASE_URL ?? "https://excel-swiss-knife.github.io/esk-online/").replace(/\/*$/, "/");

// Excel mostra un solo catalogo di tipo cartella condivisa: tutte le versioni usano questo e la cartella %LOCALAPPDATA%\ESK Neo,
// ognuna con il proprio file. Il pulsante in ESK desktop usa gli stessi valori: non cambiarli.
const CATALOG_ID = "{B1E5C0A4-7D0B-4C55-9E0E-3A6F5D1C2E71}";
const OLD_DEV_CATALOG_ID = "{B1E5C0A4-7D0B-4C55-9E0E-3A6F5D1C2E72}"; // fino alla 0.6.1

export const CHANNELS = {
  prod: { baseUrl: site, id: "4969434b-5a1c-476f-90e1-fb490688dfd8", suffix: "", file: "manifest.xml", installers: { it: "installa-esk-neo.cmd", en: "install-esk-neo.cmd" } },
  beta: { baseUrl: `${site}beta/`, suffix: " BETA" },
  dev: { baseUrl: `${site}dev/`, id: "4969434b-5a1c-476f-90e1-fb490688dfda", suffix: " DEV", file: "manifest-dev.xml", installers: { it: "installa-esk-neo-dev.cmd", en: "install-esk-neo-dev.cmd" } },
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

/** Installatore per Windows, in italiano o in inglese: solo ASCII, perché cmd.exe non legge l'UTF-8. */
export function renderInstaller(name, lang) {
  const texts = JSON.parse(readFileSync(join(root, `installer/${lang}.json`), "utf8"));
  const c = CHANNELS[name];
  const other = CHANNELS[name === "dev" ? "prod" : "dev"];
  const text = readFileSync(join(root, "installer/installa.template.cmd"), "utf8")
    // I testi per primi: contengono a loro volta altri segnaposto
    .replace(/\{\{T:(\w+)\}\}/g, (_, key) => {
      if (!(key in texts)) throw new Error(`installer/${lang}.json: manca "${key}"`);
      return texts[key];
    })
    .replaceAll("{{NAME}}", `${NAME}${c.suffix}`)
    .replaceAll("{{ID}}", c.id)
    .replaceAll("{{CATALOG_ID}}", CATALOG_ID)
    .replaceAll("{{OLD_DEV_CATALOG_ID}}", OLD_DEV_CATALOG_ID)
    .replaceAll("{{MANIFEST_FILE}}", c.file)
    .replaceAll("{{DEV_MANIFEST_FILE}}", CHANNELS.dev.file)
    .replaceAll("{{OTHER_NAME}}", `${NAME}${other.suffix}`)
    .replaceAll("{{OTHER_MANIFEST_FILE}}", other.file)
    .replaceAll("{{MANIFEST_URL}}", `${c.baseUrl}manifest.xml`)
    .replaceAll("{{CHANNEL}}", name)
    .replaceAll("{{TAGLINE}}", texts.slogan + (c.suffix && ` -${c.suffix}`))
    .replaceAll("{{VERDE}}", "\x1b[32m") // colori ANSI della console
    .replaceAll("{{NERO}}", "\x1b[30m")
    .replace(/\r?\n/g, "\r\n"); // cmd.exe vuole CRLF
  if (/[^\x00-\x7f]/.test(text)) throw new Error("installa.template.cmd e i suoi testi devono contenere solo caratteri ASCII");
  return text;
}
