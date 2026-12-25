/**
 * chrome-icons.tsx is the suite's one copy (outside Docs) of Docs' quick-access
 * Save / Undo / Redo, its pane Close, menu Check and submenu chevron. Until
 * Docs reads them from here, each must carry exactly Docs' path data, and no
 * other app may keep a copy of its own.
 */
import { readFileSync, readdirSync, statSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

const root = join(__dirname, '..', '..', '..')
const read = (rel: string) => readFileSync(join(root, rel), 'utf8')

/** the `d` attributes inside `export function <name>(...) { ... }` */
function pathsOf(src: string, name: string): string[] {
  const start = src.indexOf(`export function ${name}(`)
  if (start < 0) return []
  const end = src.indexOf('\n}\n', start)
  return [...src.slice(start, end).matchAll(/\sd="([^"]+)"/g)].map((m) => m[1]!)
}

const docs = read('apps/docs/src/renderer/components/icons.tsx')
const shared = read('packages/ui/src/chrome-icons.tsx')

const ICONS = ['IconSave', 'IconUndo', 'IconRedo', 'IconClose', 'IconCheck', 'IconChevronRight']

describe('chrome icons', () => {
  it.each(ICONS)('%s is the Docs drawing', (name) => {
    const ours = pathsOf(shared, name)
    expect(ours.length).toBeGreaterThan(0)
    expect(ours).toEqual(pathsOf(docs, name))
  })

  it('no app outside Docs keeps its own copy of Save / Undo / Redo', () => {
    // the first path of each: Save's floppy, Undo's and Redo's arrow heads
    const marks = [
      pathsOf(docs, 'IconSave')[0]!,
      pathsOf(docs, 'IconUndo')[0]!,
      pathsOf(docs, 'IconRedo')[0]!,
    ]
    const hits: string[] = []
    const walk = (dir: string) => {
      for (const name of readdirSync(join(root, dir))) {
        if (name === 'node_modules' || name === 'out' || name === 'dist') continue
        const rel = `${dir}/${name}`
        if (statSync(join(root, rel)).isDirectory()) walk(rel)
        else if (/\.tsx?$/.test(name) && marks.some((m) => read(rel).includes(m))) hits.push(rel)
      }
    }
    for (const app of readdirSync(join(root, 'apps'))) {
      if (app !== 'docs' && statSync(join(root, 'apps', app)).isDirectory()) walk(`apps/${app}/src`)
    }
    walk('packages/ui/src')
    expect(hits).toEqual(['packages/ui/src/chrome-icons.tsx'])
  })
})
