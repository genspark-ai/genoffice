/**
 * The shared Office glyphs (src/office-glyphs/) are Docs' Word for Mac
 * drawings under the same keys. Until Docs reads them from here, each entry
 * must stay byte-identical to the Docs copy, so a glyph means the same picture
 * in every app.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { OFFICE_GLYPHS, type OfficeGlyphName } from '../src/office-glyphs'

const root = join(__dirname, '..', '..', '..')
const read = (rel: string) => readFileSync(join(root, rel), 'utf8')

/** `  key: { ... },` blocks of a glyph table, keyed by name */
function entries(src: string): Map<string, string> {
  const out = new Map<string, string>()
  const lines = src.split('\n')
  for (let i = 0; i < lines.length; i++) {
    const m = /^ {2}(\w+): \{$/.exec(lines[i]!)
    if (!m) continue
    let k = i
    while (k < lines.length && lines[k] !== '  },') k++
    if (k === lines.length) throw new Error(`glyph ${m[1]} does not close with "  },"`)
    out.set(m[1]!, lines.slice(i, k + 1).join('\n'))
    i = k
  }
  return out
}

const docs = new Map<string, string>()
for (const file of [
  'word-icons.tsx',
  'word-icons-layout.tsx',
  'word-icons-design.tsx',
  'word-icons-review.tsx',
]) {
  for (const [k, v] of entries(read(`apps/docs/src/renderer/components/${file}`))) docs.set(k, v)
}
const shared = new Map<string, string>()
for (const file of ['index.tsx', 'layout.tsx', 'design.tsx', 'review.tsx']) {
  for (const [k, v] of entries(read(`packages/ui/src/office-glyphs/${file}`))) shared.set(k, v)
}

describe('shared Office glyphs', () => {
  it('carries a set of glyphs', () => {
    expect(shared.size).toBeGreaterThan(40)
  })
  it.each([...shared.keys()])('%s is the Docs drawing', (key) => {
    expect(shared.get(key)).toBe(docs.get(key))
  })
  // The entries above lean on helpers that stand outside them (Review's page,
  // book, pencil and magnifier, the marks of Accept and Reject), so a helper
  // redrawn in Docs alone would pass entry by entry. These three files are
  // Docs' files whole, apart from where they import the Glyph type from.
  it.each(['design', 'layout', 'review'])('%s.tsx is the Docs file, helpers included', (name) => {
    const body = (src: string) =>
      src
        .split('\n')
        .filter((line) => !line.startsWith('import '))
        .join('\n')
    expect(body(read(`packages/ui/src/office-glyphs/${name}.tsx`))).toBe(
      body(read(`apps/docs/src/renderer/components/word-icons-${name}.tsx`)),
    )
  })
})

/**
 * suite.tsx: the glyphs the suite draws for commands Docs has no button for.
 * Every one is listed here, so a glyph added there is a glyph reviewed here;
 * none may take a Docs key (it would shadow Docs' drawing) or repeat another
 * entry's drawing under a second name.
 */
const SUITE_KEYS = [
  'duplicate',
  'dateTime32',
  'object32',
  'viewOutline32',
  'headerFooter',
  'smartArtAddShape',
  'smartArtReset',
  'smartArtAddBullet',
  'smartArtTextPane',
  'smartArtRightToLeft',
  'smartArtMoveBefore',
  'smartArtMoveAfter',
  'smartArtLayout',
  'delete32',
  'switchRowCol',
  'altText',
  'crop',
]
const suite = entries(read('packages/ui/src/office-glyphs/suite.tsx'))

describe('suite glyphs', () => {
  it('lists every glyph suite.tsx draws', () => {
    expect([...suite.keys()].sort()).toEqual([...SUITE_KEYS].sort())
  })
  it.each(SUITE_KEYS)('%s is in the one table, on the 16 or 32 grid', (key) => {
    expect(OFFICE_GLYPHS).toHaveProperty(key)
    expect([16, 32]).toContain(OFFICE_GLYPHS[key as OfficeGlyphName].box)
  })
  it.each(SUITE_KEYS)('%s takes no Docs key', (key) => {
    expect(docs.has(key)).toBe(false)
  })
  // (Docs' own table draws Insert ▸ Page Break again as Layout ▸ Breaks, one
  // command on two tabs; that pair is Docs' and is checked above as Docs drew it)
  it('draws no suite picture twice under two names', () => {
    const body = (src: string) => src.split('\n').slice(1).join('\n').replace(/\s+/g, '')
    const seen = new Map<string, string>()
    for (const [k, v] of shared) seen.set(body(v), k)
    for (const [k, v] of suite) {
      const b = body(v)
      expect(seen.get(b), `${k} repeats ${seen.get(b)}`).toBeUndefined()
      seen.set(b, k)
    }
  })
})
