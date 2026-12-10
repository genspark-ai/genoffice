#!/usr/bin/env node
/**
 * Excalidraw fetches fonts and locale files at runtime. Copy them next to the
 * renderer so the app does not depend on a CDN when offline.
 */
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'
import { fileURLToPath } from 'node:url'

const APP_ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..')
const DEST = path.join(APP_ROOT, 'src', 'renderer', 'public', 'excalidraw-assets')

function copyDir(from, to) {
  if (!fs.existsSync(from)) return 0
  fs.mkdirSync(to, { recursive: true })
  let count = 0
  for (const entry of fs.readdirSync(from, { withFileTypes: true })) {
    const source = path.join(from, entry.name)
    const target = path.join(to, entry.name)
    if (entry.isDirectory()) count += copyDir(source, target)
    else {
      fs.copyFileSync(source, target)
      count++
    }
  }
  return count
}

try {
  const require = createRequire(import.meta.url)
  let root = path.dirname(require.resolve('@excalidraw/excalidraw'))
  while (!fs.existsSync(path.join(root, 'package.json'))) {
    const parent = path.dirname(root)
    if (parent === root) throw new Error('Could not locate the Excalidraw package.')
    root = parent
  }
  const prod = path.join(root, 'dist', 'prod')
  let files = 0
  files += copyDir(path.join(prod, 'fonts'), path.join(DEST, 'fonts'))
  files += copyDir(path.join(prod, 'locales'), path.join(DEST, 'locales'))
  if (!files) console.warn('[copy-excalidraw-assets] No Excalidraw fonts/locales found.')
  else console.log(`[copy-excalidraw-assets] Copied ${files} files.`)
} catch (error) {
  console.warn(`[copy-excalidraw-assets] ${error.message}`)
}
