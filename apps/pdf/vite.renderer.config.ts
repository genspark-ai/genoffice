import { cpSync, createReadStream, existsSync, statSync } from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig, type Plugin } from 'vite'
import { nodeShimAliasesWithMemfs } from '@genoffice/host/vite-browser'

// The PDF editor as a static browser app. Word opens a PDF in it (a frame of
// the Docs page, served from Docs' dist/pdf), and it builds on its own for
// development. The back end (src/main, written for Electron's main process)
// runs in the page over the in-memory file system; src/browser stands in for
// Electron.
const here = dirname(fileURLToPath(import.meta.url))
const require = createRequire(import.meta.url)
const pdfjsRoot = dirname(require.resolve('pdfjs-dist/package.json'))

/** PDF.js loads its CMaps, standard fonts and wasm decoders from pdfjs/ next to the page */
function copyPdfjsAssets(): Plugin {
  let outDir = ''
  return {
    name: 'copy-pdfjs-assets',
    configResolved(config) {
      if (config.command !== 'build') return
      outDir = resolve(config.root, config.build.outDir)
    },
    // the dev server serves them from the package
    configureServer(server) {
      server.middlewares.use('/pdfjs/', (req, res, next) => {
        const sub = decodeURIComponent((req.url ?? '').split('?')[0]!)
        const file = resolve(pdfjsRoot, `.${sub}`)
        const inside = ['cmaps', 'standard_fonts', 'wasm'].some((d) =>
          file.startsWith(join(pdfjsRoot, d) + '/'),
        )
        if (!inside || !existsSync(file) || !statSync(file).isFile()) return next()
        createReadStream(file).pipe(res)
      })
    },
    closeBundle() {
      if (!outDir) return
      for (const sub of ['cmaps', 'standard_fonts', 'wasm']) {
        cpSync(join(pdfjsRoot, sub), join(outDir, 'pdfjs', sub), { recursive: true })
      }
    },
  }
}

export default defineConfig({
  root: 'src/renderer',
  base: './',
  plugins: [react(), copyPdfjsAssets()],
  resolve: { alias: nodeShimAliasesWithMemfs },
  build: {
    // PDF_OUT_DIR: the Docs build places the editor in its own dist/pdf
    outDir: process.env.PDF_OUT_DIR ? resolve(process.env.PDF_OUT_DIR) : resolve(here, 'dist'),
    emptyOutDir: true,
    target: 'es2022',
    chunkSizeWarningLimit: 20_000,
  },
  worker: { format: 'es' },
  server: {
    port: Number(process.env.PDF_DEV_PORT) || 5176,
    strictPort: true,
  },
})
