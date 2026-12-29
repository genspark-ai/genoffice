/**
 * recomputePivotData reads each axis value once and lets every output cell
 * visit only its own source rows, instead of filtering all rows per cell.
 */
import { describe, expect, it, vi } from 'vitest'

import { growPivotDefinition, recomputePivotData } from '../src/domain/pivot-engine'
import type { PivotDefinition, PivotLayoutLine } from '../src/gateway/xlsx-pivot'

type Cell = string | number

const line = (...members: number[]): PivotLayoutLine => ({
  t: 'data',
  members,
  depth: members.length,
  dataField: 0,
})
const grand: PivotLayoutLine = { t: 'grand', members: [], depth: 0, dataField: 0 }

/// The last field holds the values, every other one is an axis field.
function pivot(
  axisItems: readonly (readonly Cell[])[],
  layout: Pick<PivotDefinition, 'rowFields' | 'colFields' | 'rowLines' | 'colLines'>,
  dataField: Partial<PivotDefinition['dataFields'][number]> = {},
): PivotDefinition {
  return {
    outputRef: 'A1',
    firstDataRow: 1,
    firstDataCol: 1,
    fields: [...axisItems, []].map((sharedItems, index) => ({ name: `F${index}`, sharedItems })),
    fieldItems: [...axisItems, []].map((items) => items.map((_, x) => ({ x, hidden: false }))),
    ...layout,
    dataFields: [{ name: 'Sum', field: axisItems.length, subtotal: 'sum', ...dataField }],
    pageFields: [],
    filters: [],
    sourceSheet: 'Data',
    sourceRef: 'A1:C1',
    unsupported: [],
  }
}

describe('recomputePivotData row index', () => {
  it('reads each source cell a bounded number of times, however many cells are output', () => {
    const names = Array.from({ length: 50 }, (_, index) => `Item ${index}`)
    const regions = ['East', 'West']
    let reads = 0
    const rows = Array.from(
      { length: 400 },
      (_, index) =>
        new Proxy<Cell[]>([names[index % 50]!, regions[index % 2]!, index], {
          get(target, property, receiver) {
            reads += 1
            return Reflect.get(target, property, receiver)
          },
        }),
    )
    const { data } = recomputePivotData(
      pivot([names, regions], {
        rowFields: [0],
        colFields: [1],
        rowLines: [...names.map((_, index) => line(index)), grand],
        colLines: [line(0), line(1), grand],
      }),
      [['F0', 'F1', 'F2'], ...rows],
    )
    expect(data[0]).toEqual([1400, null, 1400])
    expect(data[50]).toEqual([39800, 40000, 79800])
    // Per row: two axis values, then its value in the cell and in each of the three totals.
    expect(reads).toBe(400 * 6)
  })

  it('refreshes a top filter without scanning the source once per member', () => {
    const names = Array.from({ length: 50 }, (_, i) => `Item ${i}`)
    const base = pivot([names], {
      rowFields: [0],
      colFields: [],
      rowLines: names.map((_, i) => line(i)),
      colLines: [grand],
    })
    const rows = names.map((name, i) => [name, i + 1])
    const read = vi.fn(() => names[0])
    Object.defineProperty(rows[0]!, 0, { get: read })
    const { definition } = growPivotDefinition(
      { ...base, filters: [{ kind: 'value', field: 0, dataField: 0, op: 'top', count: 2 }] },
      [['F0', 'F1'], ...rows, ['item 0', 48]],
    )
    // Item 0 ties Item 48 and wins by display order.
    expect(definition.fieldItems[0]?.filter((item) => !item.hidden).map((item) => item.x)).toEqual([
      0, 49,
    ])
    expect(read.mock.calls.length).toBeLessThan(10)
  })

  it('keeps members apart whose text looks like a joined key', () => {
    const first = ['a', 'a;1=s:b', '1,2', '1']
    const second = ['b;1=s:c', 'c', '3', '2,3']
    const months = ['Jan', 'Feb']
    const source: Cell[][] = [['F0', 'F1', 'F2', 'F3']]
    first.forEach((name, index) => {
      source.push([name, second[index]!, 'Jan', 10 ** index], [name, second[index]!, 'Feb', 5])
    })
    const layout = {
      rowFields: [0, 1],
      colFields: [2],
      rowLines: first.map((_, index) => line(index, index)),
      colLines: [line(0), line(1)],
    }
    const items = [first, second, months]
    expect(recomputePivotData(pivot(items, layout), source).data).toEqual([
      [1, 5],
      [10, 5],
      [100, 5],
      [1000, 5],
    ])
    const running = pivot(items, layout, { showDataAs: 'runTotal', baseField: 2 })
    expect(recomputePivotData(running, source).data).toEqual([
      [1, 6],
      [10, 15],
      [100, 105],
      [1000, 1005],
    ])
  })

  it('ranks ties in both directions without counting empty members', () => {
    const names = ['A', 'B', 'C', 'D', 'E', 'F']
    const source: Cell[][] = [
      ['F0', 'F1'],
      ['A', 20],
      ['B', -2],
      ['D', 3],
      ['E', 3],
      ['F', 20],
    ]
    const layout = {
      rowFields: [0],
      colFields: [],
      rowLines: names.map((_, i) => line(i)),
      colLines: [grand],
    }
    const rank = (showDataAs: 'rankAscending' | 'rankDescending') =>
      recomputePivotData(pivot([names], layout, { showDataAs, baseField: 0 }), source).data.flat()
    expect(rank('rankAscending')).toEqual([4, 1, null, 2, 2, 4])
    expect(rank('rankDescending')).toEqual([1, 5, null, 3, 3, 1])
  })

  it('adds the values of a cell in source order', () => {
    // 1e16 + 1 - 1e16 is 0 in this order and 1 when the large values cancel first.
    const source: Cell[][] = [
      ['F0', 'F1'],
      ['x', 1e16],
      ['X ', 1],
      ['x', -1e16],
    ]
    const definition = pivot([['x']], {
      rowFields: [0],
      colFields: [],
      rowLines: [line(0), grand],
      colLines: [grand],
    })
    expect(recomputePivotData(definition, source).data).toEqual([[0], [0]])
  })
})
