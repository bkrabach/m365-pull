import { defineConfig } from "vite"

export default defineConfig(({ command }) => ({
  // Local runtime settings must never be copied into a production bundle.
  // AO supplies /ao-config.json independently when the container starts.
  publicDir: command === "serve" ? "public" : false,
  server: {
    port: 5173,
    host: true, // bind to all interfaces so the dev server is LAN-reachable
  },
  build: {
    target: "es2022",
    outDir: "dist",
  },
}))
