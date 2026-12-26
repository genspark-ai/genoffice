import { describe, expect, it } from 'vitest'

import { sortExpansion, type SortBounds } from '../src/renderer/sort-expansion'

type Cell = string | number | null

/// A sheet from its rows; the reads are counted.
function sheetOf(rows: readonly (readonly Cell[])[]) {
  const reads: [number, number][] = []
  const width = Math.max(0, ...rows.map((row) => row.length))
  return {
    reads,
    hasData: (row: number, column: number): boolean => {
      reads.push([row, column])
      return (rows[row]?.[column] ?? null) !== null
    },
    last: { row: rows.length - 1, column: width - 1 },
  }
}

const bounds = (
  startRow: number,
  endRow: number,
  startColumn: number,
  endColumn: number,
): SortBounds => ({ startRow, endRow, startColumn, endColumn })

/// Name, Score, City in A to C, rows 1 to 4; column D is empty and F holds notes.
const TABLE: readonly (readonly Cell[])[] = [
  ['Name', 'Score', 'City', null, null, 'note'],
  ['Cara', 70, 'Rome', null, null, 'note'],
  ['Ann', 90, 'Oslo', null, null, 'note'],
  ['Bob', 80, 'Bern', null, null, 'note'],
]

describe('sortExpansion', () => {
  const expand = (selection: SortBounds, rows = TABLE) => {
    const sheet = sheetOf(rows)
    return sortExpansion(sheet.hasData, selection, sheet.last)
  }

  it('has nothing to offer when nothing lies next to the selection', () => {
    expect(expand(bounds(0, 3, 0, 2))).toBeNull()
    expect(expand(bounds(0, 3, 5, 5))).toBeNull()
    expect(expand(bounds(0, 3, 0, 5))).toBeNull()
  })

  it('takes in the data on the right', () => {
    expect(expand(bounds(1, 3, 0, 0))).toEqual({ range: bounds(1, 3, 0, 2), keyOffset: 0 })
  })

  it('takes in the data on the left, and still sorts by the selected column', () => {
    expect(expand(bounds(1, 3, 2, 2))).toEqual({ range: bounds(1, 3, 0, 2), keyOffset: 2 })
  })

  it('takes in both sides of one column inside a table', () => {
    expect(expand(bounds(1, 3, 1, 1))).toEqual({ range: bounds(1, 3, 0, 2), keyOffset: 1 })
  })

  it('takes in both sides of several selected columns', () => {
    const wide = TABLE.map((row) => [...row.slice(0, 3), 'x', 'y'])
    expect(expand(bounds(0, 3, 1, 2), wide)).toEqual({ range: bounds(0, 3, 0, 4), keyOffset: 1 })
  })

  it('stops at an empty column: what lies behind the gap is another block', () => {
    // D is empty: the notes in F are not reached from C, nor the table from E
    expect(expand(bounds(0, 3, 2, 2))?.range).toEqual(bounds(0, 3, 0, 2))
    expect(expand(bounds(0, 3, 4, 4))).toEqual({ range: bounds(0, 3, 4, 5), keyOffset: 0 })
    // and from D itself only the table is, E being empty too
    expect(expand(bounds(0, 3, 3, 3))?.range).toEqual(bounds(0, 3, 0, 3))
  })

  it('keeps the selected rows, whatever lies above and below them', () => {
    const offer = expand(bounds(2, 3, 1, 1))
    expect(offer?.range).toEqual(bounds(2, 3, 0, 2))
  })

  it('only counts data in the selected rows', () => {
    const rows: Cell[][] = [
      ['above', 1],
      [null, 2],
      [null, 3],
      ['below', 4],
    ]
    expect(expand(bounds(1, 2, 1, 1), rows)).toBeNull()
    // one filled cell in the rows is data next to the selection
    expect(expand(bounds(1, 3, 1, 1), rows)).toEqual({ range: bounds(1, 3, 0, 1), keyOffset: 1 })
  })

  it('keeps the sort on the same sheet column after the selection grew', () => {
    for (const column of [0, 1, 2]) {
      const offer = expand(bounds(0, 3, column, column))!
      expect(offer.range.startColumn + offer.keyOffset).toBe(column)
    }
  })

  it('reads whole columns down to the last used row only', () => {
    const sheet = sheetOf(TABLE)
    const wholeColumn = bounds(0, 1_048_575, 1, 1)
    const offer = sortExpansion(sheet.hasData, wholeColumn, sheet.last)
    // still whole columns: the rows are the selected ones
    expect(offer).toEqual({ range: bounds(0, 1_048_575, 0, 2), keyOffset: 1 })
    expect(Math.max(...sheet.reads.map(([row]) => row))).toBeLessThanOrEqual(sheet.last.row)
    // A and C answer at their first row; only the empty D is read to the end
    expect(sheet.reads).toHaveLength(2 + TABLE.length)
  })

  it('reads nothing below the used rows or outside the sheet', () => {
    const below = sheetOf(TABLE)
    expect(sortExpansion(below.hasData, bounds(10, 20, 1, 1), below.last)).toBeNull()
    expect(below.reads).toHaveLength(0)

    const edges = sheetOf(TABLE)
    expect(sortExpansion(edges.hasData, bounds(0, 3, 0, 5), edges.last)).toBeNull()
    expect(edges.reads).toHaveLength(0)
  })

  it('has nothing to offer on an empty sheet', () => {
    expect(sortExpansion(() => false, bounds(0, 9, 0, 0), { row: 0, column: 0 })).toBeNull()
  })
})
