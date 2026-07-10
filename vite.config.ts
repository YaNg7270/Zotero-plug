import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { existsSync, readFileSync } from "node:fs";
import { resolve } from "node:path";

const pfxPath = resolve(process.cwd(), "certs", "localhost.pfx");
const httpsOptions = existsSync(pfxPath)
  ? {
      pfx: readFileSync(pfxPath),
      passphrase: "citation-map"
    }
  : undefined;

export default defineConfig(({ mode }) => ({
  plugins: [react()],
  server: {
    https: httpsOptions,
    host: "localhost",
    port: 3000
  },
  build: {
    outDir: "dist",
    sourcemap: mode !== "portable"
  }
}));
