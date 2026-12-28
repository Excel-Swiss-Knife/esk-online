import { defineConfig, type Plugin } from "vite";
import react from "@vitejs/plugin-react";
// @ts-expect-error: script JavaScript senza tipi, usato anche da build-manifest.mjs
import { CHANNELS, currentChannel, releaseDate, version } from "../../scripts/channels.mjs";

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
    define: { __ESK_BUILD__: JSON.stringify({ channel, version, date: releaseDate(), name: `ESK Online${CHANNELS[channel].suffix}`, betaUrl: CHANNELS.beta.baseUrl, installer: CHANNELS[channel].installer ?? "" }) },
    plugins: [react(), ...(channel === "prod" ? [] : [noIndex]), ...(channel === "beta" ? [betaProgram] : [])],
    server: command === "serve" ? { port: 3000, strictPort: true, https: await httpsOptions() } : undefined,
    build: {
      outDir: "../../dist",
      emptyOutDir: true,
      chunkSizeWarningLimit: 1000,
    },
  };
});
