#!/usr/bin/env node
/**
 * Guards the "no external network calls" rule of the browser build.
 *
 * 1. Every app page carries a Content-Security-Policy that keeps all fetches,
 *    scripts, styles, fonts, images, frames and workers on the page's own
 *    origin (plus blob:/data:). The browser enforces this at run time.
 * 2. Network APIs (fetch, XMLHttpRequest, WebSocket, EventSource, sendBeacon,
 *    importScripts) appear only in the files listed below, each of which reads
 *    bundled assets, blob:/data: URLs, or (packages/host) the Foundry API the
 *    page is served by.
 * 3. No page or stylesheet loads anything from an http(s) URL, and no source
 *    or built bundle names a known telemetry, CDN-font or AI endpoint.
 *
 * Usage: node tools/check-no-network.mjs   (exit 1 on any violation)
 */
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs'
import { join, relative } from 'node:path'
import { fileURLToPath } from 'node:url'

const ROOT = join(fileURLToPath(import.meta.url), '../..')
const APPS = ['docs', 'sheets', 'slides', 'pdf']

/** files allowed to call a network API, and why */
const NETWORK_ALLOW = new Map([
  ['packages/host/src/foundry.ts', 'the Foundry API on the origin that serves the widget'],
  ['apps/docs/src/renderer/browser/desktop-api.ts', 'bundled assets'],
  ['apps/docs/src/renderer/browser/pdfium-loader.ts', 'the bundled PDFium wasm (PDF import)'],
  ['apps/docs/src/renderer/doc-bytes.ts', 'blob:/data: document bytes'],
  ['apps/docs/src/renderer/editor/graphics-fill.ts', 'blob: picture bytes'],
  ['apps/docs/src/renderer/editor/picture-bytes.ts', 'blob: picture bytes'],
  ['apps/docs/src/renderer/reduce-pictures.ts', 'blob: picture bytes'],
  ['apps/pdf/src/browser/backend.ts', 'bundled fonts'],
  ['apps/pdf/src/main/wasm-path.ts', 'the bundled PDFium and HarfBuzz wasm'],
  ['apps/sheets/src/worker/worker.ts', 'the bundled xlsx-engine wasm'],
  [
    'apps/desktop/src/main/index.ts',
    'the genoffice: scheme serving the bundled pages from file: URLs (the session cancels every http(s)/ws(s) request)',
  ],
  ['apps/slides/src/browser/backend.ts', 'bundled fonts'],
  ['apps/slides/src/renderer/components/Ribbon.tsx', 'blob: picture bytes'],
  ['apps/slides/src/renderer/export-fonts.ts', 'bundled and blob: fonts'],
  ['apps/slides/src/renderer/image-loader.ts', 'blob: slide media'],
])

const NETWORK_API =
  /\bfetch\(|\bXMLHttpRequest\b|\bnew WebSocket\(|\bEventSource\(|\bsendBeacon\(|\bimportScripts\(/
const FORBIDDEN_HOSTS =
  /\b(?:fonts\.googleapis\.com|fonts\.gstatic\.com|googletagmanager\.com|google-analytics\.com|sentry\.io|posthog\.com|segment\.io|mixpanel\.com|amplitude\.com|api\.openai\.com|api\.anthropic\.com|generativelanguage\.googleapis\.com|(?:api|www)\.genspark\.ai|unpkg\.com|cdn\.jsdelivr\.net|cdnjs\.cloudflare\.com)\b/
const REMOTE_LOAD =
  /(?:<(?:script|link|img|iframe)\b[^>]*\b(?:src|href)=["']https?:|@import\s+(?:url\()?["']?https?:|url\(\s*["']?https?:)/i

const SOURCE_EXT = /\.(?:[cm]?[jt]sx?|css|html)$/

function walk(dir, out = []) {
  if (!existsSync(dir)) return out
  for (const name of readdirSync(dir)) {
    if (name === 'node_modules' || name.startsWith('.')) continue
    const path = join(dir, name)
    if (statSync(path).isDirectory()) walk(path, out)
    else out.push(path)
  }
  return out
}

/** strip // and /* comments so prose about fetch() does not count */
function code(text) {
  return text.replace(/\/\*[\s\S]*?\*\//g, '').replace(/(^|[^:\\'"`])\/\/.*$/gm, '$1')
}

const errors = []
const rel = (p) => relative(ROOT, p).split('\\').join('/')

// 1. CSP on every app page
const REQUIRED_CSP = {
  'default-src': ["'self'"],
  'connect-src': ["'self'", 'blob:', 'data:'],
  'script-src': ["'self'", "'wasm-unsafe-eval'"],
  // not covered by default-src: an injected <base>, <form> or plugin
  'base-uri': ["'none'"],
  'form-action': ["'none'"],
  'object-src': ["'none'"],
}
const PAGES = [
  ...APPS.map((app) => join(ROOT, 'apps', app, 'src/renderer/index.html')),
  join(ROOT, 'apps/desktop/src/home/index.html'),
]
for (const page of PAGES) {
  const app = relative(join(ROOT, 'apps'), page).split(/[\\/]/)[0]
  if (!existsSync(page)) {
    errors.push(`apps/${app}: no src/renderer/index.html`)
    continue
  }
  const html = readFileSync(page, 'utf8')
  const meta = html.match(
    /http-equiv=["']Content-Security-Policy["'][^>]*content=(?:"([^"]+)"|'([^']+)')/i,
  )
  if (!meta) {
    errors.push(`${rel(page)}: no Content-Security-Policy meta tag`)
    continue
  }
  const directives = new Map(
    (meta[1] ?? meta[2])
      .split(';')
      .map((d) => d.trim().split(/\s+/))
      .filter((parts) => parts[0])
      .map(([name, ...values]) => [name, values]),
  )
  for (const [name, allowed] of Object.entries(REQUIRED_CSP)) {
    const values = directives.get(name)
    if (!values) {
      errors.push(`${rel(page)}: CSP lacks ${name}`)
      continue
    }
    const extra = values.filter((v) => !allowed.includes(v))
    if (extra.length) errors.push(`${rel(page)}: CSP ${name} allows ${extra.join(' ')}`)
  }
  for (const [name, values] of directives) {
    const remote = values.filter((v) => /^(?:https?:|wss?:|\*)/.test(v) || /\.[a-z]{2,}$/i.test(v))
    if (remote.length) errors.push(`${rel(page)}: CSP ${name} allows remote ${remote.join(' ')}`)
  }
}

// 2 and 3 over the sources
const roots = [
  ...APPS.map((a) => join(ROOT, 'apps', a, 'src')),
  join(ROOT, 'apps', 'desktop', 'src'),
  ...readdirSync(join(ROOT, 'packages')).map((p) => join(ROOT, 'packages', p, 'src')),
]
for (const root of roots) {
  for (const file of walk(root)) {
    if (!SOURCE_EXT.test(file)) continue
    const path = rel(file)
    const text = readFileSync(file, 'utf8')
    const body = /\.(?:css|html)$/.test(file) ? text : code(text)
    if (/\.[cm]?[jt]sx?$/.test(file) && NETWORK_API.test(body) && !NETWORK_ALLOW.has(path))
      errors.push(
        `${path}: calls a network API; read local/blob data, or add it to NETWORK_ALLOW with a reason`,
      )
    if (REMOTE_LOAD.test(body)) errors.push(`${path}: loads a resource from an http(s) URL`)
    const host = body.match(FORBIDDEN_HOSTS)
    if (host) errors.push(`${path}: names external endpoint ${host[0]}`)
  }
}
for (const path of NETWORK_ALLOW.keys())
  if (!existsSync(join(ROOT, path)))
    errors.push(`NETWORK_ALLOW lists ${path}, which no longer exists`)

// 3 over built output, when there is any
for (const app of APPS) {
  for (const file of walk(join(ROOT, 'apps', app, 'dist'))) {
    if (!/\.(?:js|css|html)$/.test(file)) continue
    const text = readFileSync(file, 'utf8')
    const host = text.match(FORBIDDEN_HOSTS)
    if (host) errors.push(`${rel(file)}: built bundle names external endpoint ${host[0]}`)
    if (/\.(?:css|html)$/.test(file) && REMOTE_LOAD.test(text))
      errors.push(`${rel(file)}: loads a resource from an http(s) URL`)
  }
}

if (errors.length) {
  console.error(`check-no-network: ${errors.length} problem(s)\n  ${errors.join('\n  ')}`)
  process.exit(1)
}
console.log('check-no-network: ok')
