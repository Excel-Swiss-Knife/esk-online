// Le versioni di ESK Online e il loro manifest. Ognuna ha id e nome propri, così convivono in Excel.
//   prod   → sito pubblico, costruito dal ramo main
//   dev    → stesso sito, sottocartella /dev/, costruito dal ramo dev
//   local  → https://localhost:3000, per chi sviluppa
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

export const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const template = readFileSync(join(root, "manifest/manifest.template.xml"), "utf8");
export const version = JSON.parse(readFileSync(join(root, "package.json"), "utf8")).version;

// L'indirizzo pubblico si può cambiare con la variabile ESK_BASE_URL.
const site = (process.env.ESK_BASE_URL ?? "https://excel-swiss-knife.github.io/esk-online/").replace(/\/*$/, "/");

export const CHANNELS = {
  prod: { baseUrl: site, id: "4969434b-5a1c-476f-90e1-fb490688dfd8", suffix: "", installer: "ESK-Online-Setup.exe", catalogId: "B1E5C0A4-7D0B-4C55-9E0E-3A6F5D1C2E71" },
  dev: { baseUrl: `${site}dev/`, id: "4969434b-5a1c-476f-90e1-fb490688dfda", suffix: " DEV", installer: "ESK-Online-DEV-Setup.exe", catalogId: "B1E5C0A4-7D0B-4C55-9E0E-3A6F5D1C2E72" },
  local: { baseUrl: "https://localhost:3000/", id: "4969434b-5a1c-476f-90e1-fb490688dfd9", suffix: " (locale)" },
};

/** Versione da costruire: variabile ESK_CHANNEL, altrimenti quella pubblica. */
export function currentChannel() {
  const name = process.env.ESK_CHANNEL || "prod";
  if (!(name in CHANNELS)) throw new Error(`ESK_CHANNEL sconosciuto: ${name}`);
  return name;
}

function render(name, officeVersion, revision) {
  const c = CHANNELS[name];
  return template
    .replace(/<!--[\s\S]*?-->\n/, "")
    .replaceAll("{{BASE_URL}}", c.baseUrl)
    .replaceAll("{{ID}}", c.id)
    .replaceAll("{{VERSION}}", officeVersion)
    .replaceAll("{{REVISION}}", revision)
    .replaceAll("{{NAME_SUFFIX}}", c.suffix);
}

/** Impronta del manifest senza il numero di versione: cambia solo se cambiano menu, testi, icone o indirizzi. */
export function manifestRevision(name) {
  return createHash("sha256").update(render(name, "", "")).digest("hex").slice(0, 8);
}

export function renderManifest(name) {
  // Office vuole 4 numeri e il validatore Microsoft rifiuta le versioni sotto la 1.0: la 0.3.2 diventa 1.0.3.2
  return render(name, `1.${version}`, manifestRevision(name));
}

/** Valori per installer/installer.iss. */
export function renderInstallerConfig(name) {
  const c = CHANNELS[name];
  const defines = {
    Name: `ESK Online${c.suffix}`,
    Version: version,
    Channel: name,
    ManifestId: c.id,
    CatalogId: c.catalogId,
    OutputName: c.installer.replace(/\.exe$/, ""),
  };
  return Object.entries(defines).map(([k, v]) => `#define ${k} "${v}"\r\n`).join("");
}
