import { describe, expect, it } from 'vitest'
import {
  canMergeRange,
  cellAt,
  cellsInRange,
  expandRange,
  rangeBounds,
  stepRange,
  tabRange,
  wholeTable,
  type TableRange,
} from '../src/renderer/table-range'

type Cell = { row: number; col: number; gridSpan?: number; rowSpan?: number }

/** 3 x 3 with no merges */
const plain: Cell[] = [0, 1, 2].flatMap((row) => [0, 1, 2].map((col) => ({ row, col })))
/** 3 x 3 whose top-left 2 x 2 is one merged cell */
const merged: Cell[] = [
  { row: 0, col: 0, gridSpan: 2, rowSpan: 2 },
  { row: 0, col: 2 },
  { row: 1, col: 2 },
  { row: 2, col: 0 },
  { row: 2, col: 1 },
  { row: 2, col: 2 },
]

const range = (a: [number, number], f: [number, number] = a): TableRange => ({
  sourceId: 't',
  anchor: { row: a[0], col: a[1] },
  focus: { row: f[0], col: f[1] },
})

describe('picked table cells', () => {
  it('spans the rectangle between anchor and focus, whichever way it was dragged', () => {
    expect(rangeBounds(plain, range([2, 1], [0, 0]))).toEqual({
      row1: 0,
      col1: 0,
      row2: 2,
      col2: 1,
    })
    expect(cellsInRange(plain, range([1, 1], [0, 2])).map((c) => [c.row, c.col])).toEqual([
      [0, 1],
      [0, 2],
      [1, 1],
      [1, 2],
    ])
  })

  it('grows to take in a merge it touches', () => {
    expect(rangeBounds(merged, range([1, 1], [1, 2]))).toEqual({
      row1: 0,
      col1: 0,
      row2: 1,
      col2: 2,
    })
    expect(cellsInRange(merged, range([1, 1], [1, 2]))).toHaveLength(3)
  })

  it('finds the merge that covers a grid position', () => {
    expect(cellAt(merged, { row: 1, col: 1 })).toMatchObject({ row: 0, col: 0 })
    expect(cellAt(merged, { row: 1, col: 2 })).toMatchObject({ row: 1, col: 2 })
  })

  it('an arrow moves the pick one cell over, and past a merge in one step', () => {
    expect(stepRange(plain, range([1, 1]), 'right', false)).toMatchObject({
      anchor: { row: 1, col: 2 },
      focus: { row: 1, col: 2 },
    })
    expect(stepRange(merged, range([0, 0]), 'right', false).focus).toEqual({ row: 0, col: 2 })
    expect(stepRange(merged, range([0, 0]), 'down', false).focus).toEqual({ row: 2, col: 0 })
    expect(stepRange(merged, range([2, 1]), 'up', false).focus).toEqual({ row: 0, col: 0 })
  })

  it('stops at the table edge', () => {
    const r = range([0, 0])
    expect(stepRange(plain, r, 'left', false)).toBe(r)
    expect(stepRange(plain, r, 'up', false)).toBe(r)
  })

  it('Shift+arrow keeps the anchor and moves the focus', () => {
    expect(stepRange(plain, range([1, 1]), 'down', true)).toMatchObject({
      anchor: { row: 1, col: 1 },
      focus: { row: 2, col: 1 },
    })
  })

  it('Tab walks the cells in reading order and stays put at either end', () => {
    expect(tabRange(plain, range([0, 2]), 1).focus).toEqual({ row: 1, col: 0 })
    expect(tabRange(merged, range([0, 0]), 1).focus).toEqual({ row: 0, col: 2 })
    const last = range([2, 2])
    expect(tabRange(plain, last, 1)).toBe(last)
    expect(tabRange(plain, range([1, 0]), -1).focus).toEqual({ row: 0, col: 2 })
  })

  it('Select Row / Column take the whole rows or columns the pick crosses', () => {
    expect(expandRange(plain, range([1, 2]), 'rows')).toMatchObject({
      anchor: { row: 1, col: 0 },
      focus: { row: 1, col: 2 },
    })
    expect(expandRange(plain, range([0, 1], [1, 1]), 'cols')).toMatchObject({
      anchor: { row: 0, col: 1 },
      focus: { row: 2, col: 1 },
    })
    expect(wholeTable('t', merged)).toMatchObject({
      anchor: { row: 0, col: 0 },
      focus: { row: 2, col: 2 },
    })
  })

  it('Merge needs more than one cell', () => {
    expect(canMergeRange(plain, range([0, 0]))).toBe(false)
    expect(canMergeRange(plain, range([0, 0], [0, 1]))).toBe(true)
    expect(canMergeRange(merged, range([0, 0]))).toBe(false)
  })
})
