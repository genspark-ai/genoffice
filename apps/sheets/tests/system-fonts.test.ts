// The sheets pickers keep every fontFamiliesFor(lang) candidate listed no matter
// what queryLocalFonts reports (docs parity): the render layer falls back per
// name (cell-font-fallback.ts), so hiding machine-missing candidates would only
// shrink the choices — the bug that made the CJK names vanish on machines
// that enumerate none of them.
import { describe, expect, it } from 'vitest'
import { SIMPLIFIED_CJK_FAMILIES } from '@genoffice/i18n'

import { fontFamilyGroups } from '../src/renderer/system-fonts'

// a machine that enumerates none of the CJK candidates (e.g. a slim mac build)
const LATIN_ONLY_MACHINE = ['Arial', 'Courier New', 'Helvetica', 'Menlo']

describe('fontFamilyGroups', () => {
  it('keeps \u5b8b\u4f53 / \u5fae\u8f6f\u96c5\u9ed1 / PingFang SC listed under zh even when enumeration lacks them', () => {
    const { common } = fontFamilyGroups('zh', LATIN_ONLY_MACHINE, 'Aptos')
    expect(common).toContain('\u5b8b\u4f53')
    expect(common).toContain('\u5fae\u8f6f\u96c5\u9ed1')
    expect(common).toContain('PingFang SC')
    // every Simplified CJK candidate survives an enumeration that names none of them
    for (const family of SIMPLIFIED_CJK_FAMILIES) expect(common).toContain(family)
  })

  it('orders Simplified CJK candidates ahead of the Latin ones under zh', () => {
    const { common } = fontFamilyGroups('zh', LATIN_ONLY_MACHINE, 'Aptos')
    for (const family of SIMPLIFIED_CJK_FAMILIES.slice(0, 3)) {
      expect(common.indexOf(family)).toBeLessThan(common.indexOf('Arial'))
    }
  })

  it('keeps the Chinese candidates under en too, after the Latin ones', () => {
    const { common } = fontFamilyGroups('en', LATIN_ONLY_MACHINE, 'Aptos')
    expect(common).toContain('\u5b8b\u4f53')
    expect(common).toContain('\u5fae\u8f6f\u96c5\u9ed1')
    expect(common).toContain('PingFang SC')
    expect(common.indexOf('Arial')).toBeLessThan(common.indexOf('\u5b8b\u4f53'))
  })

  it('still lists every candidate when the enumeration is empty or unavailable', () => {
    const { common, system } = fontFamilyGroups('zh', [], 'Aptos')
    for (const family of SIMPLIFIED_CJK_FAMILIES) expect(common).toContain(family)
    expect(system).toEqual([])
  })

  it('builds the system section as the candidates-deduped remainder', () => {
    const { common, system } = fontFamilyGroups('en', [...LATIN_ONLY_MACHINE, 'Arial'], 'Aptos')
    // enumerated names a candidate already covers (Arial) never appear twice
    for (const family of common) expect(system).not.toContain(family)
    expect(common).toContain('Arial')
    for (const family of ['Helvetica', 'Menlo']) expect(system).toContain(family)
  })

  it('prepends an uninstalled echo family once, without leaking into the system section', () => {
    const { common, system } = fontFamilyGroups('zh', LATIN_ONLY_MACHINE, 'NSimSun')
    expect(common[0]).toBe('NSimSun')
    expect(common.filter((f) => f === 'NSimSun')).toHaveLength(1)
    expect(system).not.toContain('NSimSun')
  })
})
