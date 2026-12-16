import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import { nodeShimAliasesWithMemfs } from '@genoffice/host/vite-browser'
import { univerFieldStores } from './vite-univer-fields'

// Excel as a static browser app: `vite build` writes dist/ (relative URLs, so it
// can be served from any path, a Foundry widget set's included). The xlsx
// engine is the Rust crate built for WebAssembly by scripts/build-wasm.mjs into
// src/renderer/public/xlsx-engine.wasm, which the build copies next to index.html.

export default defineConfig({
  root: 'src/renderer',
  base: './',
  plugins: [react(), univerFieldStores()],
  // the worker's save pipeline writes through node:fs: the in-memory file system
  resolve: { alias: nodeShimAliasesWithMemfs },
  build: {
    outDir: '../../dist',
    emptyOutDir: true,
    target: 'es2022',
    chunkSizeWarningLimit: 20_000,
  },
  // workers are bundled with their own plugin list
  worker: { format: 'es', plugins: () => [univerFieldStores()] },
  server: {
    port: Number(process.env.SHEETS_DEV_PORT) || 5174,
    strictPort: true,
  },
})
