import { describe, expect, it } from 'vitest'

import {
  createEditJournal,
  recordPageSetup,
  recordStructuralOp,
} from '../src/renderer/edit-journal'
import {
  computePageBoundaries,
  effectivePageBreaks,
  movePageBreak,
  printablePagePt,
  snapBoundaryIndex,
} from '../src/renderer/page-break-preview'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

describe('printablePagePt', () => {
  it('defaults to A4 portrait with normal margins', () => {
    const page = printablePagePt({})
    expect(page.width).toBeCloseTo((8.27 - 1.4) * 72, 5)
    expect(page.height).toBeCloseTo((11.69 - 1.5) * 72, 5)
  })

  it('swaps the axes in landscape and honors paper/margin choices', () => {
    const page = printablePagePt({ paperSize: 1, orientation: 'landscape', margins: 'narrow' })
    expect(page.width).toBeCloseTo((11 - 0.5) * 72, 5)
    expect(page.height).toBeCloseTo((8.5 - 1.5) * 72, 5)
  })

  it('subtracts custom margins', () => {
    const page = printablePagePt({
      paperSize: 1,
      margins: { left: 0.5, right: 1.5, top: 2, bottom: 0.25, header: 0.3, footer: 0.3 },
    })
    expect(page.width).toBeCloseTo((8.5 - 2) * 72, 5)
    expect(page.height).toBeCloseTo((11 - 2.25) * 72, 5)
  })
})

describe('computePageBoundaries', () => {
  // 100px rows are 75pt scaled at 1; a 200pt page fits two rows.
  const rows100 = () => 100

  it('places automatic boundaries where the next row would overflow', () => {
    const boundaries = computePageBoundaries(rows100, 7, 200, 1, [])
    expect(boundaries).toEqual([
      { index: 2, manual: false },
      { index: 4, manual: false },
      { index: 6, manual: false },
    ])
  })

  it('manual breaks reset the accumulator and suppress the auto break there', () => {
    const boundaries = computePageBoundaries(rows100, 6, 200, 1, [1])
    expect(boundaries).toEqual([
      { index: 1, manual: true },
      { index: 3, manual: false },
      { index: 5, manual: false },
    ])
  })

  it('scale stretches page capacity and out-of-range manual ids are dropped', () => {
    expect(computePageBoundaries(rows100, 4, 200, 0.5, [0, 9])).toEqual([])
  })

  it('an oversized single row never yields a boundary at index 0', () => {
    expect(computePageBoundaries(() => 1000, 2, 200, 1, [])).toEqual([{ index: 1, manual: false }])
  })
})

describe('snapBoundaryIndex', () => {
  const cols100 = () => 100

  it('snaps to the nearest edge in either direction', () => {
    expect(snapBoundaryIndex(cols100, 10, 5, 40)).toBe(5)
    expect(snapBoundaryIndex(cols100, 10, 5, 60)).toBe(6)
    expect(snapBoundaryIndex(cols100, 10, 5, 260)).toBe(8)
    expect(snapBoundaryIndex(cols100, 10, 5, -160)).toBe(3)
  })

  it('stops at the sheet edges and steps over hidden columns', () => {
    expect(snapBoundaryIndex(cols100, 10, 5, 5000)).toBe(10)
    expect(snapBoundaryIndex(cols100, 10, 5, -5000)).toBe(0)
    expect(snapBoundaryIndex((index) => (index === 5 ? 0 : 100), 10, 5, 60)).toBe(7)
  })
})

describe('movePageBreak', () => {
  // 100px columns are 75pt; a 400pt page fits five, so the auto break sits at 5.
  const base = {
    sizeOf: () => 100,
    count: 12,
    printableSizePt: 400,
    scale: 1,
    manual: [] as number[],
    boundaries: [
      { index: 5, manual: false },
      { index: 10, manual: false },
    ],
  }

  it('pulling an automatic break inward makes it manual at the drop', () => {
    expect(movePageBreak({ ...base, from: 5, to: 3 })).toEqual({ breaks: [3], removed: false })
  })

  it('pushing a break outward shrinks the scale so the page still fits', () => {
    const moved = movePageBreak({ ...base, from: 5, to: 6 })
    expect(moved).toEqual({ breaks: [6], scale: 0.88, removed: false })
    expect(computePageBoundaries(base.sizeOf, 12, 400, 0.88, [6])[0]).toEqual({
      index: 6,
      manual: true,
    })
  })

  it('measures the stretched page from the boundary before the dragged one', () => {
    const moved = movePageBreak({ ...base, from: 10, to: 11 })
    expect(moved?.scale).toBe(0.88)
  })

  it('swallows the manual breaks it is dragged across', () => {
    const moved = movePageBreak({
      ...base,
      manual: [2, 4],
      boundaries: [
        { index: 2, manual: true },
        { index: 4, manual: true },
      ],
      from: 2,
      to: 5,
    })
    expect(moved).toEqual({ breaks: [5], removed: false })
  })

  it('swallows crossed manual breaks on an inward drag too', () => {
    const moved = movePageBreak({
      ...base,
      manual: [2, 4, 8],
      boundaries: [
        { index: 2, manual: true },
        { index: 4, manual: true },
        { index: 8, manual: true },
      ],
      from: 8,
      to: 3,
    })
    expect(moved).toEqual({ breaks: [2, 3], removed: false })
  })

  it('a manual break dropped on the sheet edge is removed; an automatic one stays', () => {
    expect(movePageBreak({ ...base, manual: [3], from: 3, to: 12 })).toEqual({
      breaks: [],
      removed: true,
    })
    expect(movePageBreak({ ...base, from: 5, to: 0 })).toBeNull()
    expect(movePageBreak({ ...base, from: 5, to: 5 })).toBeNull()
  })
})

function stateWith(setup: (state: LazyWorkbookState) => void): LazyWorkbookState {
  const state = {
    editJournal: createEditJournal(),
    sheetPageBreaks: new Map(),
  } as unknown as LazyWorkbookState
  setup(state)
  return state
}

describe('effectivePageBreaks', () => {
  it('is null before the sheet finishes indexing', () => {
    const state = stateWith(() => undefined)
    expect(effectivePageBreaks(state, 'sheet-1')).toBeNull()
  })

  it('prefers the journal set over the file set per axis', () => {
    const state = stateWith((current) => {
      current.sheetPageBreaks.set('sheet-1', { rowBreaks: [5], colBreaks: [2] })
      recordPageSetup(current.editJournal, 'sheet-1', { rowBreaks: [9] })
    })
    expect(effectivePageBreaks(state, 'sheet-1')).toEqual({ rowBreaks: [9], colBreaks: [2] })
  })

  it('shifts file breaks through structural ops and drops deleted ones', () => {
    const state = stateWith((current) => {
      current.sheetPageBreaks.set('sheet-1', { rowBreaks: [5, 10], colBreaks: [] })
      recordStructuralOp(
        current.editJournal,
        'sheet-1',
        { kind: 'remove-rows', index: 4, count: 3 },
        'Sheet1',
      )
    })
    // Row 5 fell inside the deleted band; row 10 shifts up by 3.
    expect(effectivePageBreaks(state, 'sheet-1')).toEqual({ rowBreaks: [7], colBreaks: [] })
  })
})
