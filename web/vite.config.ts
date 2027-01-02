import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { resolve } from "node:path";

const root = import.meta.dirname;

// Dev:  http://localhost:5173/          (redirect page: /redirect.html)
// Prod: https://mailai.uk/app/          (redirect page: /app/redirect.html), built into website/app
export default defineConfig(({ command }) => ({
  base: command === "build" ? "/app/" : "/",
  plugins: [react()],
  // Matches (vessels to cargoes) is live. VITE_MATCHES=0 builds without it; a literal, so that build drops the code entirely.
  define: { __MATCHES__: JSON.stringify(process.env.VITE_MATCHES !== "0") },
  // The .msg reader (drag-in mode) decodes text with iconv-lite, which needs Node's Buffer: use the npm "buffer" package.
  resolve: { alias: { buffer: "buffer/" } },
  build: {
    outDir: resolve(root, "../website/app"),
    emptyOutDir: true,
    rollupOptions: {
      input: {
        main: resolve(root, "index.html"),
        redirect: resolve(root, "redirect.html"), // MSAL v5 redirect bridge
        trymatch: resolve(root, "src/tryMatch.ts"), // homepage try box: sample matches (website/try.js loads /app/trymatch.js)
      },
      // trymatch keeps a fixed name so the homepage can load it; everything else is hashed as usual.
      output: { entryFileNames: (chunk) => (chunk.name === "trymatch" ? "trymatch.js" : "assets/[name]-[hash].js") },
    },
  },
  server: {
    port: 5173,
    strictPort: true, // the Entra registration allows exactly this port
    // Same-origin API calls in dev, like production (mailai.uk/v2/* -> Worker).
    // API_TARGET=http://127.0.0.1:8787 to use a local `wrangler dev` Worker instead.
    proxy: { "/v2": { target: process.env.API_TARGET || "https://mailai.uk", changeOrigin: true } },
  },
}));
