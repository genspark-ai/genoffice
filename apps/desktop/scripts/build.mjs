#!/usr/bin/env node
/**
 * Builds the desktop shell into out/: the main process and the preload script
 * (CommonJS, for Electron) and the home window. The editors themselves are
 * their own builds (apps/<app>/dist, `npm run build` at the root); this does
 * not rebuild them, it only checks they exist.
 */
import { build } from 'esbuild'
import { copyFileSync, existsSync, mkdirSync, rmSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const ROOT = join(fileURLToPath(import.meta.url), '../..')
const OUT = join(ROOT, 'out')
const APPS = join(ROOT, '..')

const missing = ['docs', 'sheets', 'slides'].filter(
  (app) => !existsSync(join(APPS, app, 'dist', 'index.html')),
)
if (missing.length) {
  console.error(
    `Missing editor builds: ${missing.map((a) => `apps/${a}/dist`).join(', ')}.\n` +
      'Run `npm run build` at the repository root first.',
  )
  process.exit(1)
}

rmSync(OUT, { recursive: true, force: true })
mkdirSync(join(OUT, 'home'), { recursive: true })

const node = {
  bundle: true,
  platform: 'node',
  format: 'cjs',
  target: 'node22',
  external: ['electron'],
}
await build({
  ...node,
  entryPoints: [join(ROOT, 'src/main/index.ts')],
  outfile: join(OUT, 'main.cjs'),
})
await build({
  ...node,
  entryPoints: [join(ROOT, 'src/preload/index.ts')],
  outfile: join(OUT, 'preload.cjs'),
})
// the file types, for electron-builder's file associations (one list for both)
await build({
  ...node,
  entryPoints: [join(ROOT, 'src/main/file-types.ts')],
  outfile: join(OUT, 'file-types.cjs'),
})
await build({
  bundle: true,
  platform: 'browser',
  format: 'esm',
  target: 'chrome130',
  entryPoints: [join(ROOT, 'src/home/home.ts')],
  outfile: join(OUT, 'home/home.js'),
})

copyFileSync(join(ROOT, 'src/home/index.html'), join(OUT, 'home/index.html'))
copyFileSync(join(ROOT, 'src/home/home.css'), join(OUT, 'home/home.css'))
copyFileSync(join(ROOT, '../../packages/ui/src/tokens.css'), join(OUT, 'home/tokens.css'))
copyFileSync(join(ROOT, 'build/icon.png'), join(OUT, 'home/icon.png'))
copyFileSync(join(ROOT, 'build/icon.png'), join(OUT, 'icon.png'))
console.log('desktop shell built into apps/desktop/out')
