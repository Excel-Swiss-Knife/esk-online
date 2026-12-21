// Genera i manifest dal modello:
//   manifest/manifest.xml      → sito pubblicato su GitHub Pages (per gli utenti)
//   manifest/manifest.dev.xml  → https://localhost:3000 (per lo sviluppo, id diverso così convivono)
// Se esiste dist/, copia lì manifest.xml perché sia scaricabile dal sito.
// L'indirizzo pubblico si può cambiare con la variabile ESK_BASE_URL.
import { readFileSync, writeFileSync, existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const template = readFileSync(join(root, "manifest/manifest.template.xml"), "utf8");
const pkg = JSON.parse(readFileSync(join(root, "package.json"), "utf8"));
const version = `${pkg.version}.0`; // Office vuole 4 numeri

function render({ baseUrl, id, suffix }) {
  const url = baseUrl.endsWith("/") ? baseUrl : `${baseUrl}/`;
  return template
    .replace(/<!--[\s\S]*?-->\n/, "")
    .replaceAll("{{BASE_URL}}", url)
    .replaceAll("{{ORIGIN}}", new URL(url).origin)
    .replaceAll("{{ID}}", id)
    .replaceAll("{{VERSION}}", version)
    .replaceAll("{{NAME_SUFFIX}}", suffix);
}

const prod = render({
  baseUrl: process.env.ESK_BASE_URL ?? "https://excel-swiss-knife.github.io/esk-online/",
  id: "4969434b-5a1c-476f-90e1-fb490688dfd8",
  suffix: "",
});
const dev = render({ baseUrl: "https://localhost:3000/", id: "4969434b-5a1c-476f-90e1-fb490688dfd9", suffix: " (dev)" });

writeFileSync(join(root, "manifest/manifest.xml"), prod);
writeFileSync(join(root, "manifest/manifest.dev.xml"), dev);
if (existsSync(join(root, "dist"))) writeFileSync(join(root, "dist/manifest.xml"), prod);
console.log("Manifest generati in manifest/ (e dist/ se presente).");
