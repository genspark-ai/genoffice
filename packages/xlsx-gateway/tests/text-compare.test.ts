import { describe, expect, it } from 'vitest'

import {
  compareSortTextAsc,
  compareToolbarTextAsc,
  hasCjkIdeograph,
} from '../src/domain/text-compare'

describe('hasCjkIdeograph', () => {
  it('detects common, extension A/B and compatibility Han characters', () => {
    expect(hasCjkIdeograph('\u5b89')).toBe(true)
    expect(hasCjkIdeograph('\u3400')).toBe(true) // Extension A U+3400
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

describe('compareSortTextAsc (engine profile)', () => {
  it('orders pure Han by pinyin rather than code point', () => {
    expect(compareSortTextAsc('\u5b89', '\u767d')).toBeLessThan(0)
    expect(compareSortTextAsc('\u767d', '\u6a59')).toBeLessThan(0)
    expect(compareSortTextAsc('\u6a59', '\u767d')).toBeGreaterThan(0)
  })

  it('keeps pinyin ordering when a Latin suffix follows the leading Han', () => {
    // The first differing run is Han, so pinyin decides (bai < cheng) even
    // though the strings also carry Latin suffixes.
    expect(compareSortTextAsc('\u767dx', '\u6a59y')).toBeLessThan(0)
  })

  it('uses natural numeric order for embedded digits', () => {
    expect(compareSortTextAsc('\u7b2c2\u7ae0', '\u7b2c10\u7ae0')).toBeLessThan(0)
    expect(compareSortTextAsc('item2', 'item10')).toBeLessThan(0)
  })

  it('orders Latin-led bridge rows before Han-led rows run by run', () => {
    // First run is non-Han for DOP/EU and Han for the CJK row, so the
    // segment rule places every Latin-led row ahead of every Han-led row.
    expect(compareSortTextAsc('DOP \u5e73\u53f0 69', 'EU-BU 143')).toBeLessThan(0)
    expect(compareSortTextAsc('EU-BU 143', '\u8d22\u52a1\u4e2d\u5fc3 116')).toBeLessThan(0)
    expect(
      compareSortTextAsc('\u8d22\u52a1\u4e2d\u5fc3 116', 'DOP \u5e73\u53f0 69'),
    ).toBeGreaterThan(0)
  })

  it('pins the complete Excel order of the 24 rows in issue #3310', () => {
    const rows = [
      '\u4e1a\u52a1\u89c4\u5212\u4e0e\u8425\u9500\u7ba1\u7406\u5e73\u53f0 13',
      '\u4e2d\u56fd\u54c1\u724c\u4e8b\u4e1a\u90e8 104',
      '\u4e2d\u56fd\u57fa\u5730 603',
      '\u4ea7\u54c1\u4e0e\u6280\u672f\u5e73\u53f0 59',
      '\u4eba\u529b\u8d44\u6e90\u4e2d\u5fc3 75',
      '\u5916\u8054\u90e8 12',
      '\u5de5\u7a0b\u4e0e\u81ea\u52a8\u5316\u5e73\u53f0 170',
      '\u603b\u7ba1\u7406\u5904 16',
      '\u6cd5\u52a1\u5408\u89c4\u4e0e\u77e5\u8bc6\u4ea7\u6743\u90e8 14',
      '\u6cf0\u56fd\u57fa\u5730 493',
      '\u6d77\u5916\u54c1\u724c\u4e8b\u4e1a\u90e8 253',
      '\u7a3d\u6838\u90e8 8',
      '\u884c\u653f\u670d\u52a1\u4e2d\u5fc3 78',
      '\u8ba1\u5212\u4e0e\u4f9b\u5e94\u94fe\u5e73\u53f0 229',
      '\u8bc1\u5238\u4e8b\u52a1\u90e8 3',
      '\u8d22\u52a1\u4e2d\u5fc3 116',
      '\u8d28\u91cf\u4e0e\u5408\u89c4\u5e73\u53f0 374',
      '\u901a\u7528\u7167\u660e BU 185',
      'DOP \u5e73\u53f0 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
    ]
    expect([...rows].sort(compareSortTextAsc)).toEqual([
      'DOP \u5e73\u53f0 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
      '\u8d22\u52a1\u4e2d\u5fc3 116',
      '\u4ea7\u54c1\u4e0e\u6280\u672f\u5e73\u53f0 59',
      '\u6cd5\u52a1\u5408\u89c4\u4e0e\u77e5\u8bc6\u4ea7\u6743\u90e8 14',
      '\u5de5\u7a0b\u4e0e\u81ea\u52a8\u5316\u5e73\u53f0 170',
      '\u6d77\u5916\u54c1\u724c\u4e8b\u4e1a\u90e8 253',
      '\u7a3d\u6838\u90e8 8',
      '\u8ba1\u5212\u4e0e\u4f9b\u5e94\u94fe\u5e73\u53f0 229',
      '\u4eba\u529b\u8d44\u6e90\u4e2d\u5fc3 75',
      '\u6cf0\u56fd\u57fa\u5730 493',
      '\u901a\u7528\u7167\u660e BU 185',
      '\u5916\u8054\u90e8 12',
      '\u884c\u653f\u670d\u52a1\u4e2d\u5fc3 78',
      '\u4e1a\u52a1\u89c4\u5212\u4e0e\u8425\u9500\u7ba1\u7406\u5e73\u53f0 13',
      '\u8bc1\u5238\u4e8b\u52a1\u90e8 3',
      '\u8d28\u91cf\u4e0e\u5408\u89c4\u5e73\u53f0 374',
      '\u4e2d\u56fd\u57fa\u5730 603',
      '\u4e2d\u56fd\u54c1\u724c\u4e8b\u4e1a\u90e8 104',
      '\u603b\u7ba1\u7406\u5904 16',
    ])
  })
})

describe('compareToolbarTextAsc (Univer profile)', () => {
  it('orders Han runs by pinyin and non-Han runs with the default collator', () => {
    expect(compareToolbarTextAsc('\u5b89', '\u767d')).toBeLessThan(0)
    expect(compareToolbarTextAsc('apple', 'banana')).toBeLessThan(0)
    expect(compareToolbarTextAsc('\u82f9\u679c', 'apple')).toBeGreaterThan(0)
  })

  it('ignores hyphens and apostrophes like the built-in comparator', () => {
    expect(compareToolbarTextAsc('a-b', 'ab')).toBe(0)
    expect(compareToolbarTextAsc("a'b", 'ab')).toBe(0)
    expect(compareToolbarTextAsc('EU-BU', 'EUBU')).toBe(0)
    // A punctuation run between Han runs must vanish before segmentation so it
    // cannot create an extra run slot that changes the order.
    expect(compareToolbarTextAsc('\u4e2d-\u6587', '\u4e2d\u6587')).toBe(0)
    expect(compareToolbarTextAsc("\u4e2d'\u6587", '\u4e2d\u6587')).toBe(0)
  })

  it('compares digits lexically instead of numerically', () => {
    // Text sort keeps character order: 1.25 precedes 1.5 (the second digit
    // differs before the decimal chunk is reached).
    expect(compareToolbarTextAsc('1.5', '1.25')).toBeGreaterThan(0)
    expect(compareToolbarTextAsc('item2', 'item10')).toBeGreaterThan(0)
  })

  it('produces the same #3310 column order as the engine profile', () => {
    const rows = [
      'DOP \u5e73\u53f0 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
      '\u8d22\u52a1\u4e2d\u5fc3 116',
    ]
    expect([...rows].sort(compareToolbarTextAsc)).toEqual(rows)
  })
})

describe('prefix boundary before a Han continuation', () => {
  // These pairs diverge at a letter/punctuation boundary, so the longer string
  // keeps a non-Han continuation where the shorter run hits Han. The longer
  // run sorts first under both profiles and both input orders.
  const boundaryPairs: Array<[string, string]> = [
    ['DOP BU 12', 'DOP \u5e73\u53f0 69'],
    ['AB\u7ec4', 'A\u90e8\u95e8'],
    ['A-1', 'A\u533a'],
  ]

  it.each(boundaryPairs)(
    'orders %s before %s under both profiles and both input orders',
    (first, second) => {
      for (const compare of [compareSortTextAsc, compareToolbarTextAsc]) {
        expect(compare(first, second)).toBeLessThan(0)
        expect(compare(second, first)).toBeGreaterThan(0)
      }
    },
  )

  it('splits the digit-prefix pair by profile', () => {
    // The toolbar collator compares digits lexically, so the longer digit run
    // continues in non-Han characters and '12' precedes the '1' plus Han row.
    // The engine collator uses numeric ordering like main's localeCompare: the
    // number 1 precedes 12, so the '1' plus Han row precedes '12' there.
    expect(compareToolbarTextAsc('12', '1\u4e2d')).toBeLessThan(0)
    expect(compareToolbarTextAsc('1\u4e2d', '12')).toBeGreaterThan(0)
    expect(compareSortTextAsc('1\u4e2d', '12')).toBeLessThan(0)
    expect(compareSortTextAsc('12', '1\u4e2d')).toBeGreaterThan(0)
  })

  it('keeps the shorter prefix first when it ends its own string', () => {
    // The prefix run is the last run, so the ordinary shorter-prefix rule
    // still applies instead of the Han-followed flip.
    for (const compare of [compareSortTextAsc, compareToolbarTextAsc]) {
      expect(compare('DOP', 'DOP BU 12')).toBeLessThan(0)
      expect(compare('DOP BU 12', 'DOP')).toBeGreaterThan(0)
      expect(compare('A', 'AB')).toBeLessThan(0)
    }
  })

  // A pairwise comparator must be a strict total order: sorting a list and its
  // reverse must reach the same sequence. The engine numeric profile is the one
  // where a prefix flip can cut a number in two and form a cycle.
  const orderDependentLists = [
    ['12', '1\u4e2d', '5'],
    ['2', '02\u533a A', '1\u90e8aA1', '111', '\u90e8B'],
  ]

  function mulberry32(seed: number): () => number {
    let state = seed
    return () => {
      state |= 0
      state = (state + 0x6d2b79f5) | 0
      let t = Math.imul(state ^ (state >>> 15), 1 | state)
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296
    }
  }

  it('is order-independent for pinned and realistic random lists under both profiles', () => {
    // Real spreadsheet cells from the genoffice#3310 column and the prefix edge cases:
    // BU/code prefixes, CJK org names and trailing counts.
    const realisticCells = [
      'DOP \u5e73\u53f0 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
      '\u8d22\u52a1\u4e2d\u5fc3 116',
      '\u4ea7\u54c1\u4e0e\u6280\u672f\u5e73\u53f0 59',
      '\u6cd5\u52a1\u5408\u89c4\u4e0e\u77e5\u8bc6\u4ea7\u6743\u90e8 14',
      '\u5de5\u7a0b\u4e0e\u81ea\u52a8\u5316\u5e73\u53f0 170',
      '\u6d77\u5916\u54c1\u724c\u4e8b\u4e1a\u90e8 253',
      '\u7a3d\u6838\u90e8 8',
      '\u8ba1\u5212\u4e0e\u4f9b\u5e94\u94fe\u5e73\u53f0 229',
      '\u4eba\u529b\u8d44\u6e90\u4e2d\u5fc3 75',
      '\u6cf0\u56fd\u57fa\u5730 493',
      '\u901a\u7528\u7167\u660e BU 185',
      '\u5916\u8054\u90e8 12',
      '\u884c\u653f\u670d\u52a1\u4e2d\u5fc3 78',
      '\u4e1a\u52a1\u89c4\u5212\u4e0e\u8425\u9500\u7ba1\u7406\u5e73\u53f0 13',
      '\u8bc1\u5238\u4e8b\u52a1\u90e8 3',
      '\u8d28\u91cf\u4e0e\u5408\u89c4\u5e73\u53f0 374',
      '\u4e2d\u56fd\u57fa\u5730 603',
      '\u4e2d\u56fd\u54c1\u724c\u4e8b\u4e1a\u90e8 104',
      '\u603b\u7ba1\u7406\u5904 16',
      'DOP BU 12',
      'DOP',
      'DOP ',
      'AB\u7ec4',
      'A\u90e8\u95e8',
      'A-1',
      'A\u533a',
      '12',
      '1\u4e2d',
      '1',
      '5',
      '111',
      '2',
      '02\u533a A',
      '1\u90e8aA1',
      '\u90e8B',
    ]
    const rand = mulberry32(20261223)
    const pick = <T>(items: readonly T[]): T => items[Math.floor(rand() * items.length)] as T

    const check = (list: readonly string[]): void => {
      for (const compare of [compareSortTextAsc, compareToolbarTextAsc]) {
        // Collation intentionally equates some distinct strings (base-sensitivity
        // case, numeric leading zeros, stripped hyphen/apostrophe). Break those
        // ties by the raw value so this asserts order independence against
        // cycles rather than stable-sort placement of equivalent strings.
        const totalCompare = (a: string, b: string): number =>
          compare(a, b) || (a < b ? -1 : a > b ? 1 : 0)
        const forward = [...list].sort(totalCompare)
        const reversed = [...list].reverse().sort(totalCompare)
        expect(forward).toEqual(reversed)
      }
    }

    orderDependentLists.forEach(check)

    for (let i = 0; i < 12000; i += 1) {
      const length = 2 + Math.floor(rand() * 5)
      check(Array.from({ length }, () => pick(realisticCells)))
    }
  })
})

describe('segment comparator is transitive', () => {
  const triple = ['DOP \u5e73\u53f0 69', 'EU-BU 143', '\u8d22\u52a1\u4e2d\u5fc3 116']

  function permutations<T>(items: readonly T[]): T[][] {
    if (items.length <= 1) return [[...items]]
    const out: T[][] = []
    items.forEach((item, index) => {
      const rest = [...items.slice(0, index), ...items.slice(index + 1)]
      for (const perm of permutations(rest)) out.push([item, ...perm])
    })
    return out
  }

  it('gives one order for every permutation under both profiles', () => {
    for (const compare of [compareSortTextAsc, compareToolbarTextAsc]) {
      const outcomes = new Set(
        permutations(triple).map((order) => JSON.stringify([...order].sort(compare))),
      )
      expect(outcomes.size).toBe(1)
      expect([...outcomes][0]).toBe(JSON.stringify(triple))
    }
  })
})
