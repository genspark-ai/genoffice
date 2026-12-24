import { describe, expect, it } from 'vitest'
import { InMemoryWorkbookAdapter } from '../src/domain/in-memory-workbook'
import { computeSortedRowOrder } from '../src/domain/sort-range'

describe('computeSortedRowOrder non-finite keys', () => {
  it('sorts finite numbers deterministically around non-finite keys', () => {
    const rows = [[3], [NaN], [1], [Infinity], [2], [-Infinity]] as const
    const first = computeSortedRowOrder(
      rows.map((r) => [...r]),
      0,
      true,
    )
    // finite ascending first, then non-finite, blanks last per Excel order
    expect(first.slice(0, 3).map((i) => rows[i]![0])).toEqual([1, 2, 3])
    // repeated runs are identical (no NaN-comparator flakiness)
    for (let k = 0; k < 10; k++) {
      expect(
        computeSortedRowOrder(
          rows.map((r) => [...r]),
          0,
          true,
        ),
      ).toEqual(first)
    }
  })

  it('keeps normal numeric order unchanged', () => {
    const rows = [[3], [1], [2]] as const
    expect(
      computeSortedRowOrder(
        rows.map((r) => [...r]),
        0,
        true,
      ),
    ).toEqual([1, 2, 0])
    expect(
      computeSortedRowOrder(
        rows.map((r) => [...r]),
        0,
        false,
      ),
    ).toEqual([0, 2, 1])
  })
})

describe('sort_range over formatted cells', () => {
  it('guards each cell on its display value, so a currency sort plans', () => {
    const adapter = new InMemoryWorkbookAdapter({
      revision: 0,
      sheets: [
        {
          id: 'sheet-1',
          name: 'Sheet1',
          cells: {
            A1: { value: 'Amount' },
            A2: { value: '$30.00', rawValue: 30 },
            A3: { value: '$10.00', rawValue: 10 },
            A4: { value: '$20.00', rawValue: 20 },
          },
        },
      ],
    })
    // The precondition used to carry the raw serial, which the CAS then
    // compared against the "$30.00" display text — the whole sort threw.
    const plan = adapter.plan({
      dslVersion: 1,
      transactionId: 'tx-1',
      baseRevision: 0,
      summary: 'sort by amount',
      operations: [
        {
          op: 'sort_range',
          sheetId: 'sheet-1',
          range: 'A1:A4',
          byColumn: 'A',
          order: 'asc',
          hasHeader: true,
        },
      ],
    })
    // Raw values move, so the number format is not corrupted into text.
    expect(plan.cellChanges.map((change) => change.after.value)).toEqual([10, 20, 30])
  })
})

describe('computeSortedRowOrder CJK text', () => {
  const sortedKeys = (keys: readonly string[], ascending = true): string[] => {
    const rows = keys.map((key) => [key])
    const order = computeSortedRowOrder(rows, 0, ascending)
    return order.map((index) => keys[index]!)
  }

  it('orders Han characters by pinyin rather than Unicode code point', () => {
    // Code point order is an (U+5B89) < cheng (U+6A59) < bai (U+767D); pinyin is an < bai < cheng.
    expect(sortedKeys(['\u5b89', '\u6a59', '\u767d'])).toEqual(['\u5b89', '\u767d', '\u6a59'])
  })

  it('orders common Chinese words by pinyin', () => {
    // Code point order puts cheng (U+6A59) before bai (U+767D); pinyin is bai < cheng.
    expect(sortedKeys(['\u6a59\u8272', '\u5b89\u5168', '\u767d\u8272'])).toEqual([
      '\u5b89\u5168',
      '\u767d\u8272',
      '\u6a59\u8272',
    ])
  })

  it('reverses the pinyin order for descending sorts', () => {
    expect(sortedKeys(['\u5b89', '\u6a59', '\u767d'], false)).toEqual([
      '\u6a59',
      '\u767d',
      '\u5b89',
    ])
  })

  it('keeps Latin text ahead of Han text and pinyin order inside the Han group', () => {
    expect(sortedKeys(['\u767d\u8272', 'apple', '\u6a59\u8272', 'banana'])).toEqual([
      'apple',
      'banana',
      '\u767d\u8272',
      '\u6a59\u8272',
    ])
  })

  it('is order-independent on a mixed Latin/bridge/Chinese column (transitivity)', () => {
    // genoffice#3310's column mixes pure-Latin rows, Latin-prefixed CJK bridge
    // rows and pure-CJK rows. A pairwise dual-collator gate formed an
    // A < B < C < A cycle; every input permutation must now yield one order.
    const bridge = ['DOP \u5e73\u53f0 69', 'EU-BU 143', '\u8d22\u52a1\u4e2d\u5fc3 116']
    const permutations = (items: readonly string[]): string[][] => {
      if (items.length <= 1) return [[...items]]
      const out: string[][] = []
      items.forEach((item, index) => {
        const rest = [...items.slice(0, index), ...items.slice(index + 1)]
        for (const perm of permutations(rest)) out.push([item, ...perm])
      })
      return out
    }
    const outcomes = new Set(permutations(bridge).map((order) => JSON.stringify(sortedKeys(order))))
    expect(outcomes.size).toBe(1)
    expect([...outcomes][0]).toBe(
      JSON.stringify(['DOP \u5e73\u53f0 69', 'EU-BU 143', '\u8d22\u52a1\u4e2d\u5fc3 116']),
    )
  })

  it('matches Excel order on the 24 rows reported in issue #3310', () => {
    // The reporter's screenshot column; Excel puts the Latin-led bridge rows
    // first and the first Han-led row at position seven.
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
    expect(sortedKeys(rows).slice(0, 7)).toEqual([
      'DOP \u5e73\u53f0 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
      '\u8d22\u52a1\u4e2d\u5fc3 116',
    ])
  })
})
