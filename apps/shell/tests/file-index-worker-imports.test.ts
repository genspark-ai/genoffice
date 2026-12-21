import { existsSync, readFileSync, statSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { describe, expect, it } from 'vitest'

// The index worker is a worker thread, and a worker thread cannot load the
// `electron` module: one import that reaches it kills the worker as it loads,
// and search then stays empty with nothing to show for it (genoffice#3278).
const REPO = resolve(__dirname, '../../..')
const ENTRY = join(REPO, 'apps/shell/src/main/file-index/extract-worker.ts')

function fileAt(base: string): string | null {
  for (const p of [base, `${base}.ts`, `${base}.tsx`, join(base, 'index.ts')]) {
    if (existsSync(p) && statSync(p).isFile()) return p
  }
  return null
}

function resolveImport(from: string, spec: string): string | null {
  if (spec.startsWith('.')) return fileAt(resolve(dirname(from), spec.replace(/\?.*$/, '')))
  const scoped = /^@genoffice\/([^/]+)(?:\/(.+))?$/.exec(spec)
  if (!scoped) return null
  const dir = join(REPO, 'packages', scoped[1]!)
  if (!existsSync(join(dir, 'package.json'))) return null
  const pkg = JSON.parse(readFileSync(join(dir, 'package.json'), 'utf8')) as {
    exports?: string | Record<string, string | Record<string, string>>
    main?: string
  }
  const key = scoped[2] ? `./${scoped[2]}` : '.'
  const target = typeof pkg.exports === 'string' ? pkg.exports : (pkg.exports?.[key] ?? pkg.main)
  const path = typeof target === 'object' ? Object.values(target)[0] : target
  return path ? fileAt(join(dir, path)) : null
}

const IMPORT =
  /^(?:import|export)\s+(type\s+)?[^'"]*?from\s+['"]([^'"]+)['"]|^import\s+['"]([^'"]+)['"]|(?:require|import)\(\s*['"]([^'"]+)['"]\s*\)/gm

/** every import chain from the worker's entry that ends at `electron` */
function chainsToElectron(): string[] {
  const seen = new Set<string>()
  const queue: [string, string[]][] = [[ENTRY, [ENTRY]]]
  const hits: string[] = []
  while (queue.length) {
    const [file, chain] = queue.shift()!
    if (seen.has(file)) continue
    seen.add(file)
    for (const m of readFileSync(file, 'utf8').matchAll(IMPORT)) {
      if (m[1]) continue
      const spec = m[2] ?? m[3] ?? m[4]!
      if (spec === 'electron' || spec.startsWith('electron/')) {
        hits.push([...chain, spec].map((p) => p.replace(`${REPO}/`, '')).join(' -> '))
        continue
      }
      const next = resolveImport(file, spec)
      if (next) queue.push([next, [...chain, next]])
    }
  }
  return hits
}

describe('the search index worker', () => {
  it('imports nothing that reaches the electron module', () => {
    expect(chainsToElectron()).toEqual([])
  })
})
