import { existsSync, readFileSync } from "node:fs";
import { homedir } from "node:os";
import { join, resolve } from "node:path";
import { defineConfig } from "vite";
import { chatPlugin } from "./server/chat";

/**
 * Port 5305 (PORT overrides it; the manifest points at 5305). Excel loads add-ins only over https, so when the Office dev certificates exist
 * (npx office-addin-dev-certs install) the server uses them. Without them it serves http, which
 * is enough for the preview and the tests. HTTP=1 forces http.
 */
const certDir = join(homedir(), ".office-addin-dev-certs");
const port = Number(process.env.PORT ?? 5305);
const haveCerts = existsSync(join(certDir, "localhost.crt")) && !process.env.HTTP;

export default defineConfig({
  plugins: [chatPlugin()],
  server: {
    port,
    strictPort: true,
    https: haveCerts
      ? { cert: readFileSync(join(certDir, "localhost.crt")), key: readFileSync(join(certDir, "localhost.key")) }
      : undefined,
  },
  preview: { port, strictPort: true },
  build: {
    rollupOptions: {
      input: { preview: resolve("preview.html"), taskpane: resolve("taskpane.html") },
    },
  },
});
