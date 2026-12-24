// Genera dal modello:
//   manifest/manifest.xml        → versione pubblica
//   manifest/manifest.local.xml  → https://localhost:3000
// Se esiste dist/, vi copia il manifest della versione in costruzione (ESK_CHANNEL: prod o dev).
import { existsSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { currentChannel, renderManifest, root } from "./channels.mjs";

writeFileSync(join(root, "manifest/manifest.xml"), renderManifest("prod"));
writeFileSync(join(root, "manifest/manifest.local.xml"), renderManifest("local"));

const channel = currentChannel();
if (existsSync(join(root, "dist")) && channel !== "local") writeFileSync(join(root, "dist/manifest.xml"), renderManifest(channel));
console.log(`Manifest generati in manifest/ (e in dist/, se presente, per la versione "${channel}").`);
