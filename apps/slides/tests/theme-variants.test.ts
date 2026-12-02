import { describe, expect, it } from 'vitest'
import {
  BUILTIN_VARIANTS,
  OFFICE_SCHEMES,
  SCHEME_SLOTS,
  sameColors,
  schemeKey,
  variantsFor,
} from '../src/renderer/theme-variants'
import { THEME_PRESETS } from '../src/renderer/themes'

const complete = (colors: Record<string, string>) =>
  SCHEME_SLOTS.every((k) => /^[0-9A-F]{6}$/.test(colors[k] ?? '')) &&
  Object.keys(colors).length === SCHEME_SLOTS.length

describe('theme variants', () => {
  it('every scheme fills the twelve slots with RRGGBB', () => {
    for (const s of [...OFFICE_SCHEMES, ...[...BUILTIN_VARIANTS.values()].flat()])
      expect(complete(s.colors), s.name).toBe(true)
  })

  it('each built-in theme has four distinct variants, the first its own colours', () => {
    expect([...BUILTIN_VARIANTS.keys()]).toEqual(THEME_PRESETS.map((tp) => tp.name))
    for (const tp of THEME_PRESETS) {
      const variants = BUILTIN_VARIANTS.get(tp.name)!
      expect(variants).toHaveLength(4)
      expect(sameColors(variants[0]!, { name: tp.name, colors: tp.colors })).toBe(true)
      for (const v of variants.slice(1)) {
        // the same palette on the same ground: only the order of the accents moves
        expect(v.colors.dk1 + v.colors.lt1).toBe(tp.colors.dk1! + tp.colors.lt1!)
        expect(Object.values(v.colors).sort()).toEqual(Object.values(tp.colors).sort())
      }
      expect(new Set(variants.map((v) => JSON.stringify(v.colors))).size).toBe(4)
    }
  })

  it('a deck on a variant of a built-in theme is offered that theme’s variants again', () => {
    const ember = BUILTIN_VARIANTS.get('Ember')!
    expect(variantsFor(ember[2]!)).toBe(ember)
    expect(variantsFor({ name: 'Ember', colors: ember[0]!.colors })).toBe(ember)
  })

  it('another theme is offered its own colours and Office’s schemes', () => {
    const own = { name: 'Corporate', colors: { ...OFFICE_SCHEMES[0]!.colors, accent1: '123456' } }
    expect(variantsFor(own)).toEqual([own, ...OFFICE_SCHEMES])
    // a name that only looks like a built-in theme does not borrow its variants
    expect(variantsFor({ ...own, name: 'Ember 2' })[0]!.name).toBe('Ember 2')
    expect(variantsFor(OFFICE_SCHEMES[1]!)).toBe(OFFICE_SCHEMES)
    expect(variantsFor(null)).toEqual([])
  })

  it('a deck whose own scheme is named like a stock one still gets a distinct key per item', () => {
    const own = { name: 'Office', colors: { ...OFFICE_SCHEMES[0]!.colors, accent1: '123456' } }
    const offered = variantsFor(own)
    expect(offered.filter((s) => s.name === 'Office')).toHaveLength(2)
    expect(new Set(offered.map(schemeKey)).size).toBe(offered.length)
    for (const tp of THEME_PRESETS) {
      const variants = BUILTIN_VARIANTS.get(tp.name)!
      expect(new Set(variants.map(schemeKey)).size).toBe(variants.length)
    }
  })
})
