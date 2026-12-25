import { describe, expect, it } from 'vitest'

import {
  buildPivotLayout,
  type PivotLayoutSpec,
  type PivotScalar,
} from '../src/domain/pivot-layout'

/// Builds the layout while counting how often source cells are read.
function countReads(
  rows: PivotScalar[][],
  spec: PivotLayoutSpec,
): { reads: number; matrix: readonly (readonly unknown[])[] } {
  let reads = 0
  const counted = rows.map(
    (row) =>
      new Proxy(row, {
        get(target, key, receiver) {
          if (typeof key === 'string' && /^\d+$/.test(key)) reads += 1
          return Reflect.get(target, key, receiver) as unknown
        },
      }),
  )
  const { matrix } = buildPivotLayout([['Item', 'Part', 'Quarter', 'Amount'], ...counted], spec)
  return { reads, matrix }
}

const ROWS = 400
const uniqueRows = Array.from({ length: ROWS }, (_, i): PivotScalar[] => [
  `item ${i}`,
  `part ${i}`,
  `Q${(i % 4) + 1}`,
  1,
])

describe('pivot layout scaling', () => {
  const sum = { field: 'Amount', agg: 'sum' } as const
  const cases: [string, PivotLayoutSpec][] = [
    ['many items', { rowFields: ['Item'], columnField: 'Quarter', values: [sum] }],
    ['nested row levels', { rowFields: ['Item', 'Part'], values: [sum] }],
    [
      'show values as',
      {
        rowFields: ['Item'],
        columnField: 'Quarter',
        values: [{ ...sum, showDataAs: 'percentOfTotal' }],
      },
    ],
    [
      'value filter',
      {
        rowFields: ['Item'],
        values: [sum],
        filters: [{ kind: 'value', field: 'Item', valueIndex: 0, op: 'greaterThan', from: 0 }],
      },
    ],
  ]

  it.each(cases)('reads each source row a bounded number of times: %s', (_, spec) => {
    const { reads, matrix } = countReads(uniqueRows, spec)
    expect(matrix.length).toBeGreaterThan(ROWS)
    // Scanning the source once per output cell needs over 400 reads per row.
    expect(reads / ROWS).toBeLessThan(25)
  })

  it('gives tied items the same rank in a long item list', () => {
    const rows = uniqueRows.map((row, i) => [...row.slice(0, 3), Math.floor(i / 2)])
    const rank = (showDataAs: 'rankAscending' | 'rankDescending'): unknown[] =>
      countReads(rows, {
        rowFields: ['Item'],
        values: [{ ...sum, showDataAs, baseField: 'Item' }],
      }).matrix.map((line) => line[1])
    expect(rank('rankAscending').slice(1, 6)).toEqual([1, 1, 3, 3, 5])
    expect(rank('rankDescending').slice(1, 6)).toEqual([399, 399, 397, 397, 395])
  })

  it('keeps labels that contain the path separator in separate buckets', () => {
    const { matrix } = countReads(
      [
        ['a', 'b\u0000c', 'Q1', 1],
        ['a\u0000b', 'c', 'Q1', 10],
      ],
      { rowFields: ['Item', 'Part'], values: [sum] },
    )
    expect(matrix.slice(1).map((line) => line[2])).toEqual([1, 1, 10, 10, 11])
  })
})
