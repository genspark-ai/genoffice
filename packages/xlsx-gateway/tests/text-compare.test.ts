import { describe, expect, it } from 'vitest'

import {
  compareSortTextAsc,
  compareToolbarTextAsc,
  hasCjkIdeograph,
} from '../src/domain/text-compare'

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

describe('compareSortTextAsc (engine profile)', () => {
  it('orders pure Han by pinyin rather than code point', () => {
    expect(compareSortTextAsc('安', '白')).toBeLessThan(0)
    expect(compareSortTextAsc('白', '橙')).toBeLessThan(0)
    expect(compareSortTextAsc('橙', '白')).toBeGreaterThan(0)
  })

  it('keeps pinyin ordering when a Latin suffix follows the leading Han', () => {
    // The first differing run is Han, so pinyin decides (bai < cheng) even
    // though the strings also carry Latin suffixes.
    expect(compareSortTextAsc('白x', '橙y')).toBeLessThan(0)
  })

  it('uses natural numeric order for embedded digits', () => {
    expect(compareSortTextAsc('第2章', '第10章')).toBeLessThan(0)
    expect(compareSortTextAsc('item2', 'item10')).toBeLessThan(0)
  })

  it('orders Latin-led bridge rows before Han-led rows run by run', () => {
    // First run is non-Han for DOP/EU and Han for the Chinese row, so the
    // segment rule places every Latin-led row ahead of every Han-led row.
    expect(compareSortTextAsc('DOP 平台 69', 'EU-BU 143')).toBeLessThan(0)
    expect(compareSortTextAsc('EU-BU 143', '财务中心 116')).toBeLessThan(0)
    expect(compareSortTextAsc('财务中心 116', 'DOP 平台 69')).toBeGreaterThan(0)
  })

  it('pins the complete Excel order of the 24 rows in issue #3310', () => {
    const rows = [
      '业务规划与营销管理平台 13',
      '中国品牌事业部 104',
      '中国基地 603',
      '产品与技术平台 59',
      '人力资源中心 75',
      '外联部 12',
      '工程与自动化平台 170',
      '总管理处 16',
      '法务合规与知识产权部 14',
      '泰国基地 493',
      '海外品牌事业部 253',
      '稽核部 8',
      '行政服务中心 78',
      '计划与供应链平台 229',
      '证券事务部 3',
      '财务中心 116',
      '质量与合规平台 374',
      '通用照明 BU 185',
      'DOP 平台 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
    ]
    expect([...rows].sort(compareSortTextAsc)).toEqual([
      'DOP 平台 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
      '财务中心 116',
      '产品与技术平台 59',
      '法务合规与知识产权部 14',
      '工程与自动化平台 170',
      '海外品牌事业部 253',
      '稽核部 8',
      '计划与供应链平台 229',
      '人力资源中心 75',
      '泰国基地 493',
      '通用照明 BU 185',
      '外联部 12',
      '行政服务中心 78',
      '业务规划与营销管理平台 13',
      '证券事务部 3',
      '质量与合规平台 374',
      '中国基地 603',
      '中国品牌事业部 104',
      '总管理处 16',
    ])
  })
})

describe('compareToolbarTextAsc (Univer profile)', () => {
  it('orders Han runs by pinyin and non-Han runs with the default collator', () => {
    expect(compareToolbarTextAsc('安', '白')).toBeLessThan(0)
    expect(compareToolbarTextAsc('apple', 'banana')).toBeLessThan(0)
    expect(compareToolbarTextAsc('苹果', 'apple')).toBeGreaterThan(0)
  })

  it('ignores hyphens and apostrophes like the built-in comparator', () => {
    expect(compareToolbarTextAsc('a-b', 'ab')).toBe(0)
    expect(compareToolbarTextAsc("a'b", 'ab')).toBe(0)
    expect(compareToolbarTextAsc('EU-BU', 'EUBU')).toBe(0)
    // A punctuation run between Han runs must vanish before segmentation so it
    // cannot create an extra run slot that changes the order.
    expect(compareToolbarTextAsc('中-文', '中文')).toBe(0)
    expect(compareToolbarTextAsc("中'文", '中文')).toBe(0)
  })

  it('compares digits lexically instead of numerically', () => {
    // Text sort keeps character order: 1.25 precedes 1.5 (the second digit
    // differs before the decimal chunk is reached).
    expect(compareToolbarTextAsc('1.5', '1.25')).toBeGreaterThan(0)
    expect(compareToolbarTextAsc('item2', 'item10')).toBeGreaterThan(0)
  })

  it('produces the same #3310 column order as the engine profile', () => {
    const rows = [
      'DOP 平台 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
      '财务中心 116',
    ]
    expect([...rows].sort(compareToolbarTextAsc)).toEqual(rows)
  })
})

describe('prefix boundary before a Han continuation', () => {
  // These pairs diverge at a letter/punctuation boundary, so the longer string
  // keeps a non-Han continuation where the shorter run hits Han. The longer
  // run sorts first under both profiles and both input orders.
  const boundaryPairs: Array<[string, string]> = [
    ['DOP BU 12', 'DOP 平台 69'],
    ['AB组', 'A部门'],
    ['A-1', 'A区'],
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
    expect(compareToolbarTextAsc('12', '1中')).toBeLessThan(0)
    expect(compareToolbarTextAsc('1中', '12')).toBeGreaterThan(0)
    expect(compareSortTextAsc('1中', '12')).toBeLessThan(0)
    expect(compareSortTextAsc('12', '1中')).toBeGreaterThan(0)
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
    ['12', '1中', '5'],
    ['2', '02区 A', '1部aA1', '111', '部B'],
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
    // Real spreadsheet cells from the #3310 column and the prefix edge cases:
    // BU/code prefixes, Chinese org names and trailing counts.
    const realisticCells = [
      'DOP 平台 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
      '财务中心 116',
      '产品与技术平台 59',
      '法务合规与知识产权部 14',
      '工程与自动化平台 170',
      '海外品牌事业部 253',
      '稽核部 8',
      '计划与供应链平台 229',
      '人力资源中心 75',
      '泰国基地 493',
      '通用照明 BU 185',
      '外联部 12',
      '行政服务中心 78',
      '业务规划与营销管理平台 13',
      '证券事务部 3',
      '质量与合规平台 374',
      '中国基地 603',
      '中国品牌事业部 104',
      '总管理处 16',
      'DOP BU 12',
      'DOP',
      'DOP ',
      'AB组',
      'A部门',
      'A-1',
      'A区',
      '12',
      '1中',
      '1',
      '5',
      '111',
      '2',
      '02区 A',
      '1部aA1',
      '部B',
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
  const triple = ['DOP 平台 69', 'EU-BU 143', '财务中心 116']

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
