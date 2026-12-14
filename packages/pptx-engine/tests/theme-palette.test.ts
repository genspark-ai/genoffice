import { describe, it, expect } from 'vitest'
import { openPptx, createBlankPptx, themePalette, themeShadeMods } from '../src/index'
import { applyColorMods } from '../src/color'

const mods = (lumMod?: number, lumOff?: number) => ({
  ...(lumMod !== undefined ? { 'a:lumMod': { '@_val': String(lumMod) } } : {}),
  ...(lumOff !== undefined ? { 'a:lumOff': { '@_val': String(lumOff) } } : {}),
})

describe('themeShadeMods', () => {
  it('follows PowerPoint by how light the theme colour is', () => {
    expect(themeShadeMods(0)[0]).toEqual({ lumMod: 50000, lumOff: 50000 })
    expect(themeShadeMods(1)[0]).toEqual({ lumMod: 95000 })
    expect(themeShadeMods(0.1).map((m) => m.lumOff)).toEqual([90000, 75000, 50000, 25000, 10000])
    expect(themeShadeMods(0.9).map((m) => m.lumMod)).toEqual([90000, 75000, 50000, 25000, 10000])
    expect(themeShadeMods(0.5)).toEqual([
      { lumMod: 20000, lumOff: 80000 },
      { lumMod: 40000, lumOff: 60000 },
      { lumMod: 60000, lumOff: 40000 },
      { lumMod: 75000 },
      { lumMod: 50000 },
    ])
  })
})

describe('themePalette', () => {
  it('lists the slide theme slots, then five shades under each', async () => {
    const opened = await openPptx(await createBlankPptx())
    const grid = themePalette(opened.archive, opened.deck.slides[0]!)
    expect(grid).toHaveLength(6)
    expect(grid.every((row) => row.length === 10)).toBe(true)
    expect(grid[0]!.map((c) => c.scheme)).toEqual([
      'bg1',
      'tx1',
      'bg2',
      'tx2',
      'accent1',
      'accent2',
      'accent3',
      'accent4',
      'accent5',
      'accent6',
    ])
    const theme = opened.archive.readText('ppt/theme/theme1.xml')!
    const accent1 = `#${/<a:accent1>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(theme)![1]!.toUpperCase()}`
    expect(grid[0]![4]!.hex).toBe(accent1)
    for (let row = 1; row < 6; row++) {
      const cell = grid[row]![4]!
      expect(cell.scheme).toBe('accent1')
      expect(cell.hex).toBe(applyColorMods(accent1, mods(cell.lumMod, cell.lumOff)))
    }
  })
})
