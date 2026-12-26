import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { fluentArtboard } from '../src/fluent-icon'
import * as metrics from '../src/ribbon-metrics'

const SRC = join(__dirname, '../src')
const tokens = readFileSync(join(SRC, 'tokens.css'), 'utf8')

/** the custom properties one tokens.css block defines */
function block(css: string, opener: string): Set<string> {
  const start = css.indexOf(opener)
  expect(start).toBeGreaterThanOrEqual(0)
  let depth = 0
  let end = start
  for (let i = css.indexOf('{', start); i < css.length; i++) {
    if (css[i] === '{') depth++
    else if (css[i] === '}' && --depth === 0) {
      end = i
      break
    }
  }
  return new Set([...css.slice(start, end).matchAll(/(--wd-ico-[a-z-]+):/g)].map((m) => m[1]))
}

describe('ribbon glyph tokens', () => {
  const light = block(tokens, ':root {')
  const dark = block(tokens, "[data-theme='dark'] {")
  const system = block(tokens, ":root:not([data-theme='light']):not([data-theme='dark']) {")

  it('defines all 19 --wd-ico-* tokens in each of the three theme blocks', () => {
    expect(light.size).toBe(19)
    expect([...dark].sort()).toEqual([...light].sort())
    expect([...system].sort()).toEqual([...light].sort())
  })

  it('gives every glyph colour class a token that exists', () => {
    const css = readFileSync(join(SRC, 'word-glyph.css'), 'utf8')
    const used = [...css.matchAll(/var\((--wd-ico-[a-z-]+)\)/g)].map((m) => m[1])
    expect(used.length).toBeGreaterThan(0)
    for (const name of used) expect(light).toContain(name)
    expect(css).not.toMatch(/#[0-9a-f]{3,8}\b|rgb\(/i)
  })
})

describe('fluentArtboard', () => {
  const sizes = { 16: ['a'], 20: ['b'], 32: ['c'] }

  it('takes the exact artboard when the package ships it', () => {
    expect(fluentArtboard(sizes, 20)).toEqual([20, ['b']])
  })

  it('falls back to the nearest artboard, the larger one on a tie', () => {
    expect(fluentArtboard(sizes, 18)).toEqual([20, ['b']])
    expect(fluentArtboard(sizes, 24)).toEqual([20, ['b']])
    expect(fluentArtboard(sizes, 26)).toEqual([32, ['c']])
    expect(fluentArtboard({ 16: ['a'], 20: ['b'] }, 18)).toEqual([20, ['b']])
  })
})

describe('ribbon metrics', () => {
  it('keeps the numbers measured off Word for Mac', () => {
    expect(metrics).toMatchObject({
      FL_BIG: 32,
      FL_SMALL: 20,
      FL_STACK: 16,
      GLYPH_ROW: 18,
      RIBBON_BAND: 80,
      RIBBON_BAND_COMPACT: 45,
      RULER_BAR_UNIT: 22,
      STYLE_CARD: 80,
      STYLE_FRAME: 44,
      STRIP_GAP: 4,
      MIN_CARDS: 3,
      MAX_CARDS: 10,
    })
  })
})

describe('fluent generator', () => {
  // every app's table, regenerated: the checked-in file is exactly what the
  // generator writes (already as Prettier formats it), so a table edited by
  // hand, a dictionary entry that changed an app's icon, or an unformatted
  // regeneration all fail here
  const APPS = ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html', 'whiteboard']
  it.each(APPS)('%s: the checked-in table is what the generator writes', async (app) => {
    const root = join(__dirname, '../../..')
    const generator = await import('../scripts/build-fluent-icons.mjs')
    const { createRequire } = await import('node:module')
    const { dirname, resolve } = await import('node:path')
    const { pathToFileURL } = await import('node:url')
    const mapPath = join(root, `apps/${app}/scripts/fluent-icons.mjs`)
    const map = await import(pathToFileURL(mapPath).href)
    const iconsDir = join(
      dirname(createRequire(mapPath).resolve('@fluentui/svg-icons/package.json')),
      'icons',
    )
    const target = resolve(dirname(mapPath), map.OUT)
    const source = generator.render(generator.collect(map.ICONS, iconsDir), {
      exportName: map.EXPORT,
      typeName: map.TYPE,
      mapPath,
    })
    expect(readFileSync(target, 'utf8')).toBe(await generator.formatted(source, target))
  })

  // "never fork a key with another icon": a key an app's own map spells out
  // that the dictionary also has must name the dictionary's icon
  it.each(APPS)('%s: no key forks the suite dictionary', async (app) => {
    const { pathToFileURL } = await import('node:url')
    const { FLUENT_DICTIONARY } = await import('../scripts/fluent-dictionary.mjs')
    const dictionary = FLUENT_DICTIONARY as Record<string, [string, string]>
    const mapPath = join(__dirname, '../../..', `apps/${app}/scripts/fluent-icons.mjs`)
    const map = await import(pathToFileURL(mapPath).href)
    for (const [key, icon] of Object.entries(map.ICONS as Record<string, [string, string]>))
      if (key in dictionary) expect(icon, key).toEqual(dictionary[key])
  })

  it('builds the Docs table from the shared dictionary exactly as committed', async () => {
    const root = join(__dirname, '../../..')
    const generator = await import('../scripts/build-fluent-icons.mjs')
    const map = await import('../../../apps/docs/scripts/fluent-icons.mjs')
    const { createRequire } = await import('node:module')
    const { dirname } = await import('node:path')
    const mapPath = join(root, 'apps/docs/scripts/fluent-icons.mjs')
    const iconsDir = join(
      dirname(createRequire(mapPath).resolve('@fluentui/svg-icons/package.json')),
      'icons',
    )
    const out = generator.collect(map.ICONS, iconsDir)
    const committed = readFileSync(
      join(root, 'apps/docs/src/renderer/components/fluent-ribbon-icons.ts'),
      'utf8',
    )
    expect(committed.startsWith('// GENERATED by packages/ui/scripts/build-fluent-icons.mjs')).toBe(
      true,
    )
    for (const [key, artboards] of Object.entries(out as Record<string, Record<string, string[]>>))
      for (const paths of Object.values(artboards))
        for (const d of paths) expect(committed, key).toContain(d)
  })
})
