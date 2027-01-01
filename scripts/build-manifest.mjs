// Genera dal modello:
//   manifest/manifest.xml        → versione pubblica
//   manifest/manifest.local.xml  → https://localhost:3000
// Se esiste dist/, vi copia il manifest e gli installatori per Windows (italiano e inglese) della versione in costruzione (ESK_CHANNEL: prod o dev; la BETA non si installa).
import { existsSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { CHANNELS, currentChannel, renderInstaller, renderManifest, root } from "./channels.mjs";

writeFileSync(join(root, "manifest/manifest.xml"), renderManifest("prod"));
writeFileSync(join(root, "manifest/manifest.local.xml"), renderManifest("local"));

const channel = currentChannel();
if (existsSync(join(root, "dist")) && CHANNELS[channel].installers) {
  writeFileSync(join(root, "dist/manifest.xml"), renderManifest(channel));
  for (const [lang, file] of Object.entries(CHANNELS[channel].installers)) writeFileSync(join(root, "dist", file), renderInstaller(channel, lang));
}
console.log(`Manifest generati in manifest/ (e in dist/, se presente, per la versione "${channel}").`);
