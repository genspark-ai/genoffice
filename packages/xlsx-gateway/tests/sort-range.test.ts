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
    expect(sortedKeys(['安', '橙', '白'])).toEqual(['安', '白', '橙'])
  })

  it('orders common Chinese words by pinyin', () => {
    // Code point order puts cheng (U+6A59) before bai (U+767D); pinyin is bai < cheng.
    expect(sortedKeys(['橙色', '安全', '白色'])).toEqual(['安全', '白色', '橙色'])
  })

  it('reverses the pinyin order for descending sorts', () => {
    expect(sortedKeys(['安', '橙', '白'], false)).toEqual(['橙', '白', '安'])
  })

  it('keeps Latin text ahead of Han text and pinyin order inside the Han group', () => {
    expect(sortedKeys(['白色', 'apple', '橙色', 'banana'])).toEqual([
      'apple',
      'banana',
      '白色',
      '橙色',
    ])
  })

  it('is order-independent on a mixed Latin/bridge/Chinese column (transitivity)', () => {
    // Issue #3310's column mixes pure-Latin rows, Latin-prefixed Chinese bridge
    // rows and pure-Chinese rows. A pairwise dual-collator gate formed an
    // A < B < C < A cycle; every input permutation must now yield one order.
    const bridge = ['DOP 平台 69', 'EU-BU 143', '财务中心 116']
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
    expect([...outcomes][0]).toBe(JSON.stringify(['DOP 平台 69', 'EU-BU 143', '财务中心 116']))
  })

  it('matches Excel order on the 24 rows reported in issue #3310', () => {
    // The reporter's screenshot column; Excel puts the Latin-led bridge rows
    // first and the first Han-led row at position seven.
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
    expect(sortedKeys(rows).slice(0, 7)).toEqual([
      'DOP 平台 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
      '财务中心 116',
    ])
  })
})
