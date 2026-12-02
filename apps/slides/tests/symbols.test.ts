import { beforeEach, describe, expect, it } from 'vitest'
import { SYMBOL_SUBSETS, getRecentSymbols, pushRecentSymbol } from '../src/renderer/symbols'

describe('Symbol dialog data', () => {
  beforeEach(() => localStorage.clear())

  it('offers each character once, and none that draws nothing', () => {
    const all = SYMBOL_SUBSETS.flatMap((s) => s.chars)
    expect(new Set(all).size).toBe(all.length)
    expect(all).not.toContain('­')
    expect(all).not.toContain('΢')
    for (const subset of SYMBOL_SUBSETS) expect(subset.chars.length).toBeGreaterThan(10)
    expect(all).toEqual(expect.arrayContaining(['©', 'Ω', '€', '→', '≤']))
  })

  it('keeps the symbols used most recently first, each once, sixteen at most', () => {
    expect(getRecentSymbols()).toEqual([])
    pushRecentSymbol('a')
    pushRecentSymbol('b')
    expect(pushRecentSymbol('a')).toEqual(['a', 'b'])
    for (let i = 0; i < 20; i++) pushRecentSymbol(String.fromCodePoint(0x2190 + i))
    const recent = getRecentSymbols()
    expect(recent).toHaveLength(16)
    expect(recent[0]).toBe(String.fromCodePoint(0x2190 + 19))
    expect(recent).not.toContain('a')
  })

  it('reads a damaged store as empty', () => {
    localStorage.setItem('slides:recent-symbols', '{oops')
    expect(getRecentSymbols()).toEqual([])
    localStorage.setItem('slides:recent-symbols', JSON.stringify(['x', 7, '', 'x']))
    expect(getRecentSymbols()).toEqual(['x'])
  })
})
