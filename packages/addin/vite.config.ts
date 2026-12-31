import { readFileSync } from "node:fs";
import { defineConfig, type Plugin } from "vite";
import react from "@vitejs/plugin-react";
// @ts-expect-error: script JavaScript senza tipi, usato anche da build-manifest.mjs
import { CHANNELS, NAME, currentChannel, releaseDate, version } from "../../scripts/channels.mjs";

// In sviluppo Office richiede HTTPS anche su localhost: i certificati li genera office-addin-dev-certs.
async function httpsOptions() {
  try {
    const devCerts = await import("office-addin-dev-certs");
    return await devCerts.getHttpsServerOptions();
  } catch {
    return undefined;
  }
}

// Le versioni BETA e DEV stanno su un sito pubblico: almeno non devono comparire nei motori di ricerca.
const noIndex: Plugin = {
  name: "esk-noindex",
  transformIndexHtml: () => [{ tag: "meta", attrs: { name: "robots", content: "noindex, nofollow" }, injectTo: "head" }],
};

// Nomi delle funzioni dei pulsanti, per lo script di index.html che non fa perdere il primo clic.
const commandNames: Plugin = {
  name: "esk-command-names",
  transformIndexHtml(html) {
    const manifest = readFileSync(new URL("../../manifest/manifest.template.xml", import.meta.url), "utf8");
    const names = [...new Set([...manifest.matchAll(/<FunctionName>(\w+)<\/FunctionName>/g)].map((m) => m[1]))];
    if (!names.length || !html.includes("__ESK_COMMANDS__")) throw new Error("Non riesco a scrivere i comandi della barra in index.html");
    return html.replace("__ESK_COMMANDS__", JSON.stringify(names));
  },
};

// La BETA viene caricata dalle versioni installate (src/channel.ts), che devono trovarla sempre allo stesso indirizzo.
const betaProgram: Plugin = {
  name: "esk-beta-program",
  generateBundle(_, bundle) {
    const main = Object.values(bundle).find((f) => f.type === "chunk" && f.facadeModuleId?.endsWith("/src/main.tsx"));
    if (!main) this.error("Non trovo il programma principale da esporre in app.js");
    this.emitFile({ type: "asset", fileName: "app.js", source: `import "./${main.fileName}";\n` });
  },
};

export default defineConfig(async ({ command }) => {
  const channel = command === "serve" ? "local" : currentChannel();
  return {
    base: "./",
    // Letto da src/build.ts
    define: { __ESK_BUILD__: JSON.stringify({ channel, version, date: releaseDate(), name: `${NAME}${CHANNELS[channel].suffix}`, betaUrl: CHANNELS.beta.baseUrl, installers: CHANNELS[channel].installers }) },
    plugins: [react(), commandNames, ...(channel === "prod" ? [] : [noIndex]), ...(channel === "beta" ? [betaProgram] : [])],
    server: command === "serve" ? { port: 3000, strictPort: true, https: await httpsOptions() } : undefined,
    build: {
      outDir: "../../dist",
      emptyOutDir: true,
      // Licenze dei componenti finiti davvero nel programma: MIT e simili chiedono di distribuirne il testo. Aperto da InfoPage.tsx
      license: { fileName: "third-party-licenses.txt" },
      chunkSizeWarningLimit: 1000,
    },
  };
});
