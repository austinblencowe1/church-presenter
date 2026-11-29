import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
// @ts-expect-error type error without @types/node package
import process from "node:process";
// @ts-expect-error type error without @types/node package
import { readFileSync } from "node:fs";
// @ts-expect-error type error without @types/node package
import { resolve } from "node:path";
const host = process.env.TAURI_DEV_HOST;
const appVersion = JSON.parse(
  readFileSync(resolve(process.cwd(), "src-tauri/tauri.conf.json"), "utf8"),
).version;
const isTauri = process.env.TAURI === "1" || process.env.TAURI_ENV_PLATFORM !== undefined;
const base = isTauri ? "./" : "/church-presenter/app/";

// https://vite.dev/config/
export default defineConfig(() => ({
  base,
  define: {
    __APP_VERSION__: JSON.stringify(appVersion),
  },
  plugins: [
    react(),
    {
      name: "presenter-runtime-assets",
      transformIndexHtml(html) {
        return html.replace(
          'id="updates-current-version">Loading…</strong>',
          `id="updates-current-version">${appVersion}</strong>`,
        );
      },
      generateBundle() {
        for (const fileName of ["cloud-section.js", "gdrive-client-id.txt"]) {
          this.emitFile({
            type: "asset",
            fileName,
            source: readFileSync(resolve(process.cwd(), fileName)),
          });
        }
      },
    },
  ],
  build: {
    // The legacy presenter remains the app's source of truth. Build the
    // audience window alongside it so Tauri can open it in production too.
    rollupOptions: {
      input: {
        main: resolve(process.cwd(), "index.html"),
        audience: resolve(process.cwd(), "audience.html"),
      },
    },
  },

  // Vite options tailored for Tauri development and only applied in `tauri dev` or `tauri build`
  //
  // 1. prevent Vite from obscuring rust errors
  clearScreen: false,
  // 2. tauri expects a fixed port, fail if that port is not available
  server: {
    port: 1420,
    strictPort: true,
    host: host || false,
    hmr: host
      ? {
          protocol: "ws",
          host,
          port: 1421,
        }
      : undefined,
    watch: {
      // 3. tell Vite to ignore watching `src-tauri`
      ignored: ["**/src-tauri/**"],
    },
  },
}));
