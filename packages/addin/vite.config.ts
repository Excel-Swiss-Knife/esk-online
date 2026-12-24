import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
// @ts-expect-error: script JavaScript senza tipi, usato anche da build-manifest.mjs
import { CHANNELS, currentChannel, manifestRevision, version } from "../../scripts/channels.mjs";

// In sviluppo Office richiede HTTPS anche su localhost: i certificati li genera office-addin-dev-certs.
async function httpsOptions() {
  try {
    const devCerts = await import("office-addin-dev-certs");
    return await devCerts.getHttpsServerOptions();
  } catch {
    return undefined;
  }
}

export default defineConfig(async ({ command }) => {
  const channel = command === "serve" ? "local" : currentChannel();
  const { baseUrl: site } = CHANNELS[channel];
  return {
    base: "./",
    // Letto da src/build.ts
    define: { __ESK_BUILD__: JSON.stringify({ channel, version, revision: manifestRevision(channel), site, installer: CHANNELS[channel].installer ?? "" }) },
    plugins: [react()],
    server: command === "serve" ? { port: 3000, strictPort: true, https: await httpsOptions() } : undefined,
    build: {
      outDir: "../../dist",
      emptyOutDir: true,
      chunkSizeWarningLimit: 1000,
    },
  };
});
