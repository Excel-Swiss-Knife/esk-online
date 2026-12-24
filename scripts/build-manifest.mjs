// Genera dal modello:
//   manifest/manifest.xml        → versione pubblica
//   manifest/manifest.local.xml  → https://localhost:3000
//   installer/build/<versione>/  → il necessario per compilare l'installatore Windows (prod e dev)
// Se esiste dist/, vi copia il manifest della versione in costruzione (ESK_CHANNEL: prod o dev).
import { copyFileSync, existsSync, mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { currentChannel, renderInstallerConfig, renderManifest, root } from "./channels.mjs";

writeFileSync(join(root, "manifest/manifest.xml"), renderManifest("prod"));
writeFileSync(join(root, "manifest/manifest.local.xml"), renderManifest("local"));

for (const name of ["prod", "dev"]) {
  const dir = join(root, "installer/build", name);
  mkdirSync(dir, { recursive: true });
  writeFileSync(join(dir, "manifest.xml"), renderManifest(name));
  writeFileSync(join(dir, "config.iss"), renderInstallerConfig(name));
  for (const file of ["installer.iss", "esk.ico"]) copyFileSync(join(root, "installer", file), join(dir, file));
}

const channel = currentChannel();
if (existsSync(join(root, "dist")) && channel !== "local") writeFileSync(join(root, "dist/manifest.xml"), renderManifest(channel));
console.log(`Manifest generati in manifest/ (e in dist/, se presente, per la versione "${channel}").`);
