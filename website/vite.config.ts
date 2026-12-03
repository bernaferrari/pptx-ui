import { defineConfig, type Plugin } from "vite";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";
import { fileURLToPath, URL } from "node:url";

import { docsPlugin } from "./scripts/docs-plugin.ts";

const studioUrl = process.env.PPTX_UI_STUDIO_URL;
const studioToken = process.env.PPTX_UI_STUDIO_TOKEN;
const studioOrigin = process.env.PPTX_UI_WEBSITE_ORIGIN;
const studioRuntimePath = "/@pptx-ui-studio-runtime.js";
const securityHeaders = Object.freeze({
  "Cache-Control": "no-store, max-age=0",
  "Content-Security-Policy":
    "default-src 'self'; script-src 'self' 'wasm-unsafe-eval' 'sha256-Ow8kPSqsv2cMmH+RQfRgmfoGjl5dO05o3m9ps7C1Fkg='; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data:; connect-src 'self' ws:; frame-src 'self' data: blob:; object-src 'none'; base-uri 'self'; form-action 'self'; frame-ancestors 'none'",
  "Cross-Origin-Opener-Policy": "same-origin",
  "Cross-Origin-Resource-Policy": "same-origin",
  "Referrer-Policy": "no-referrer",
  "X-Content-Type-Options": "nosniff",
  "X-Frame-Options": "DENY",
});

function studioRuntimePlugin(): Plugin {
  return {
    name: "pptx-ui-studio-runtime",
    apply: "serve",
    configureServer(server) {
      server.middlewares.use((request, response, next) => {
        const pathname = new URL(request.url ?? "/", "http://vite.local").pathname;
        if (pathname !== studioRuntimePath || !studioToken) {
          next();
          return;
        }
        const source = `window.__PPTX_UI_STUDIO__=${JSON.stringify({ token: studioToken })};\n`;
        response.writeHead(200, {
          "Content-Type": "text/javascript; charset=utf-8",
          "Content-Length": String(Buffer.byteLength(source)),
          ...securityHeaders,
        });
        response.end(source);
      });
    },
    transformIndexHtml() {
      if (!studioToken) return [];
      return [
        {
          tag: "script",
          attrs: { src: studioRuntimePath },
          injectTo: "head",
        },
      ];
    },
  };
}

export default defineConfig(({ mode }) => ({
  cacheDir: mode === "standalone" ? "node_modules/.vite-standalone" : "node_modules/.vite",
  plugins: [react(), tailwindcss(), docsPlugin(), studioRuntimePlugin()],
  resolve: {
    alias: {
      "@": fileURLToPath(new URL("./src", import.meta.url)),
    },
  },
  build: {
    target: "es2022",
    rolldownOptions: { input: ["index.html", "docs/index.html"] },
  },
  server: studioUrl
    ? {
        hmr: false,
        headers: securityHeaders,
        proxy: {
          "/api/studio": {
            target: studioUrl,
            changeOrigin: false,
            configure(proxy) {
              proxy.on("proxyReq", (request) => {
                if (studioOrigin) request.setHeader("Origin", studioOrigin);
              });
            },
          },
        },
      }
    : { hmr: false, headers: securityHeaders },
  preview: { headers: securityHeaders },
  test: {
    environment: "jsdom",
    // Each worker loads an independent DOM. Bound their contention with the editor's async UI tests.
    maxWorkers: 2,
    setupFiles: "./src/test-setup.ts",
  },
}));
