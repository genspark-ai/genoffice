import { createReadStream, existsSync, statSync } from 'node:fs'
import { dirname, extname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { build, type Plugin } from 'vite'

/**
 * Word opens PDFs in the PDF editor (apps/pdf), framed from `pdf/` next to
 * its own page. A Docs build builds the editor into dist/pdf after itself; the
 * dev server serves the editor's own build (`npm run build -w @genoffice/pdf`)
 * at /pdf/.
 */
const here = dirname(fileURLToPath(import.meta.url))
const pdfApp = resolve(here, '../pdf')

const TYPES: Record<string, string> = {
  '.html': 'text/html',
  '.js': 'text/javascript',
  '.mjs': 'text/javascript',
  '.css': 'text/css',
  '.wasm': 'application/wasm',
  '.json': 'application/json',
  '.ttf': 'font/ttf',
  '.pfb': 'application/octet-stream',
  '.bcmap': 'application/octet-stream',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
}

export function pdfEditor(): Plugin {
  let outDir = ''
  return {
    name: 'docs-pdf-editor',
    configResolved(config) {
      if (config.command === 'build') outDir = resolve(config.root, config.build.outDir)
    },
    configureServer(server) {
      const dist = join(pdfApp, 'dist')
      server.middlewares.use('/pdf/', (req, res, next) => {
        const path = decodeURIComponent((req.url ?? '/').split('?')[0]!)
        const file = resolve(dist, `.${path === '/' ? '/index.html' : path}`)
        if (!file.startsWith(dist + '/') || !existsSync(file) || !statSync(file).isFile())
          return next()
        res.setHeader('Content-Type', TYPES[extname(file)] ?? 'application/octet-stream')
        createReadStream(file).pipe(res)
      })
    },
    async closeBundle() {
      if (!outDir || process.env.DOCS_SKIP_PDF_EDITOR) return
      const previous = process.env.PDF_OUT_DIR
      process.env.PDF_OUT_DIR = join(outDir, 'pdf')
      try {
        await build({
          configFile: join(pdfApp, 'vite.renderer.config.ts'),
          root: join(pdfApp, 'src/renderer'),
          logLevel: 'warn',
        })
      } finally {
        if (previous === undefined) delete process.env.PDF_OUT_DIR
        else process.env.PDF_OUT_DIR = previous
      }
    },
  }
}
