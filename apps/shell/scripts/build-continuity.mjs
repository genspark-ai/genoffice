// Builds the macOS Continuity Camera helper. The module is optional: on other
// platforms, or when the toolchain is missing, the shell simply runs without
// the feature (the menu item never appears).
import { existsSync } from 'node:fs'
import { spawnSync } from 'node:child_process'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

if (process.platform !== 'darwin') process.exit(0)

const here = dirname(fileURLToPath(import.meta.url))
const moduleDir = resolve(here, '../native/continuity-camera')
const repoRoot = resolve(here, '../../..')

const candidates = [
  join(repoRoot, 'node_modules/node-gyp/bin/node-gyp.js'),
  join(here, '../node_modules/node-gyp/bin/node-gyp.js'),
]
const nodeGyp = candidates.find((path) => existsSync(path))
if (!nodeGyp) {
  console.warn('[continuity-camera] node-gyp not found — skipping (feature disabled)')
  process.exit(0)
}

const result = spawnSync(process.execPath, [nodeGyp, 'rebuild'], {
  cwd: moduleDir,
  stdio: 'inherit',
})
if (result.status !== 0) {
  console.warn('[continuity-camera] build failed — the feature stays disabled')
}
process.exit(0)
