import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

// In sviluppo Office richiede HTTPS anche su localhost: i certificati li genera office-addin-dev-certs.
async function httpsOptions() {
  try {
    const devCerts = await import("office-addin-dev-certs");
    return await devCerts.getHttpsServerOptions();
  } catch {
    return undefined;
  }
}

export default defineConfig(async ({ command }) => ({
  base: "./",
  plugins: [react()],
  server: command === "serve" ? { port: 3000, strictPort: true, https: await httpsOptions() } : undefined,
  build: {
    outDir: "../../dist",
    emptyOutDir: true,
    chunkSizeWarningLimit: 1000,
  },
}));
