import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import { nodeShimAliasesWithMemfs } from '@genoffice/host/vite-browser'
import { fileURLToPath } from 'node:url'
import type { Plugin } from 'vite'
import { univerFieldStores } from './vite-univer-fields'

const workerRender = fileURLToPath(
  new URL('./src/renderer/worker-engine-render.ts', import.meta.url),
)

/** Resolves `@univerjs/engine-render` to the worker's stand-in. */
function workerRenderStandIn(): Plugin {
  return {
    name: 'genoffice-worker-render-stand-in',
    enforce: 'pre',
    resolveId(source) {
      return source === '@univerjs/engine-render' ? workerRender : null
    },
  }
}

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
  // workers are bundled with their own plugin list; the formula worker never
  // renders, so it gets a stand-in for the renderer (worker-engine-render.ts)
  worker: {
    format: 'es',
    plugins: () => [univerFieldStores(), workerRenderStandIn()],
  },
  server: {
    port: Number(process.env.SHEETS_DEV_PORT) || 5174,
    strictPort: true,
  },
})
