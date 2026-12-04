import { describe, expect, it } from 'vitest'

import {
  VIEW_SPLIT,
  isViewSplit,
  mainPaneScroll,
  scrollSplitPane,
  splitAtCell,
} from '../src/renderer/sheet-split'

/// a window showing rows 10..39 and columns 2..15
const VIEW = { firstRow: 10, firstColumn: 2, lastRow: 39, lastColumn: 15 } as const

describe('splitAtCell', () => {
  it('splits above and left of the active cell, the top pane showing the rows above it', () => {
    expect(splitAtCell({ ...VIEW, row: 15, column: 5 })).toEqual({
      startRow: 15,
      startColumn: 5,
      ySplit: 5,
      xSplit: 3,
    })
  })

  it('splits only left of a cell on the top row, only above one in the first column', () => {
    expect(splitAtCell({ ...VIEW, row: 10, column: 6 })).toEqual({
      startRow: -1,
      startColumn: 6,
      ySplit: 0,
      xSplit: 4,
    })
    expect(splitAtCell({ ...VIEW, row: 20, column: 2 })).toEqual({
      startRow: 20,
      startColumn: -1,
      ySplit: 10,
      xSplit: 0,
    })
  })

  it('splits the window into four equal panes from its top-left cell', () => {
    expect(splitAtCell({ ...VIEW, row: 10, column: 2 })).toEqual({
      startRow: 25,
      startColumn: 9,
      ySplit: 15,
      xSplit: 7,
    })
  })
})

describe('scrollSplitPane', () => {
  const split = { startRow: 15, startColumn: 5, ySplit: 5, xSplit: 3 }

  it('moves the top pane over the rows and keeps its size', () => {
    expect(scrollSplitPane(split, 'rows', 3, 999)).toEqual({ ...split, startRow: 18 })
    expect(scrollSplitPane(split, 'columns', -1, 99)).toEqual({ ...split, startColumn: 4 })
  })

  it('stops at the first row and the last one', () => {
    // the pane's first row cannot go above row 1
    expect(scrollSplitPane(split, 'rows', -100, 999).startRow).toBe(5)
    expect(scrollSplitPane(split, 'rows', 5000, 999).startRow).toBe(999)
    expect(scrollSplitPane(split, 'rows', 0, 999)).toBe(split)
  })

  it('leaves an axis without a pane alone', () => {
    const vertical = { startRow: -1, startColumn: 5, ySplit: 0, xSplit: 3 }
    expect(scrollSplitPane(vertical, 'rows', 3, 999)).toBe(vertical)
  })
})

describe('isViewSplit', () => {
  it('tells a view split from the sheet freeze', () => {
    expect(isViewSplit({ unitId: 'u', ySplit: 1, [VIEW_SPLIT]: true })).toBe(true)
    expect(isViewSplit({ unitId: 'u', ySplit: 1 })).toBe(false)
    expect(isViewSplit(undefined)).toBe(false)
  })
})

describe('mainPaneScroll', () => {
  const split = { startRow: 29, startColumn: 5, ySplit: 11, xSplit: 3 }

  it('keeps the main pane where it was when the top pane moves', () => {
    expect(mainPaneScroll({ row: 60, column: 4 }, split)).toEqual({ row: 60, column: 4 })
  })

  it('pushes it below the top pane when it would sit inside it', () => {
    expect(mainPaneScroll({ row: 0, column: 0 }, split)).toEqual({ row: 18, column: 2 })
  })

  it('leaves an axis without a pane alone', () => {
    expect(mainPaneScroll({ row: 0, column: 0 }, { ...split, ySplit: 0, startRow: -1 })).toEqual({
      row: 0,
      column: 2,
    })
  })
})
