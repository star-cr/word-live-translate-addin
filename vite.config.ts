import { defineConfig } from "vite";
import fs from "node:fs";
import path from "node:path";
import os from "node:os";

function getHttpsConfig() {
  const certDir = path.join(os.homedir(), ".office-addin-dev-certs");
  const keyPath = path.join(certDir, "localhost.key");
  const certPath = path.join(certDir, "localhost.crt");

  if (fs.existsSync(keyPath) && fs.existsSync(certPath)) {
    return {
      key: fs.readFileSync(keyPath),
      cert: fs.readFileSync(certPath),
    };
  }
  return undefined;
}

export default defineConfig({
  base: "./",
  server: {
    port: 3000,
    https: getHttpsConfig(),
    headers: {
      "Access-Control-Allow-Origin": "*",
    },
  },
  build: {
    outDir: "dist",
    rollupOptions: {
      input: {
        taskpane: path.resolve(__dirname, "taskpane.html"),
      },
    },
  },
});
