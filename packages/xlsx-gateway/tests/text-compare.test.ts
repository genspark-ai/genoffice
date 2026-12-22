import { describe, expect, it } from 'vitest'

import { compareSortTextAsc, hasCjkIdeograph } from '../src/domain/text-compare'

describe('hasCjkIdeograph', () => {
  it('detects common, extension A/B and compatibility Han characters', () => {
    expect(hasCjkIdeograph('安')).toBe(true)
    expect(hasCjkIdeograph('㐀')).toBe(true) // Extension A U+3400
    expect(hasCjkIdeograph('𠀀')).toBe(true) // Extension B U+20000
    expect(hasCjkIdeograph(String.fromCodePoint(0xf900))).toBe(true) // Compatibility Ideograph
  })

  it('does not classify non-Han scripts or ASCII as CJK', () => {
    expect(hasCjkIdeograph('가')).toBe(false) // Hangul
    expect(hasCjkIdeograph('あ')).toBe(false) // Hiragana
    expect(hasCjkIdeograph('A')).toBe(false)
    expect(hasCjkIdeograph('1')).toBe(false)
    expect(hasCjkIdeograph('')).toBe(false)
  })
})

describe('compareSortTextAsc', () => {
  it('orders pure Han by pinyin rather than code point', () => {
    expect(compareSortTextAsc('安', '白')).toBeLessThan(0)
    expect(compareSortTextAsc('白', '橙')).toBeLessThan(0)
    expect(compareSortTextAsc('橙', '白')).toBeGreaterThan(0)
  })

  it('keeps pinyin ordering when a Latin suffix follows the leading Han', () => {
    // The first differing character is Han, so pinyin decides (bai < cheng) even
    // though the strings also carry Latin suffixes.
    expect(compareSortTextAsc('白x', '橙y')).toBeLessThan(0)
  })

  it('uses natural numeric order for embedded digits in CJK strings', () => {
    expect(compareSortTextAsc('第2章', '第10章')).toBeLessThan(0)
  })

  it('falls back to the default comparator when neither string is CJK', () => {
    expect(compareSortTextAsc('item2', 'item10')).toBeLessThan(0)
  })
})
