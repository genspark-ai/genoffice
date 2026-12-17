import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import { nodeShimAliases } from '@genoffice/host/vite-browser'
import { prosemirrorFastSpans } from './vite-prosemirror-spans'
import { pdfEditor } from './vite-pdf-editor'

// Word as a static browser app: `vite build` writes dist/ (relative URLs, so it
// can be served from any path, a Foundry widget set's included)
export default defineConfig({
  root: 'src/renderer',
  base: './',
  plugins: [react(), prosemirrorFastSpans(), pdfEditor()],
  resolve: { alias: nodeShimAliases },
  build: {
    outDir: '../../dist',
    emptyOutDir: true,
    target: 'es2022',
    chunkSizeWarningLimit: 20_000,
  },
  worker: { format: 'es' },
  server: {
    port: Number(process.env.DOCS_DEV_PORT) || 5173,
    strictPort: true,
  },
})
