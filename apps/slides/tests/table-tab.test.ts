import { afterEach, describe, expect, it, vi } from 'vitest'
import type { ActionCtx } from '../src/renderer/action-context'
import { navigateCell, tabPick } from '../src/renderer/table-actions'

const cells = [0, 1].flatMap((row) => [0, 1].map((col) => ({ row, col })))
const table = { type: 'table', sourceId: 'tbl', cells }
// the table as the insert leaves it: a new id and a third row
const grown = {
  type: 'table',
  sourceId: 'tbl2',
  cells: [0, 1, 2].flatMap((row) => [0, 1].map((col) => ({ row, col }))),
}
const tableStructure = vi.fn(async () => {
  // the main process answers a little later, as it does
  await new Promise((r) => setTimeout(r, 5))
  return { slide: { nodes: [grown] }, sourceId: 'tbl2' }
})

function ctxAt(row: number, col: number) {
  const ref = { row, col }
  return {
    current: 0,
    slide: { nodes: [table] },
    tableRange: { sourceId: 'tbl', anchor: ref, focus: ref },
    setTableRange: vi.fn(),
    setSelectedIds: vi.fn(),
    setEditingCell: vi.fn(),
    applySlide: vi.fn(),
  } as unknown as ActionCtx
}

describe('Tab on a picked table cell', () => {
  afterEach(() => {
    tableStructure.mockClear()
    vi.unstubAllGlobals()
  })
  const stub = () => vi.stubGlobal('window', { slidesApi: { tableStructure } })

  it('moves the pick to the next cell, and Shift+Tab to the one before', async () => {
    stub()
    const ctx = ctxAt(0, 1)
    await tabPick(ctx, 1)
    expect(ctx.setTableRange).toHaveBeenLastCalledWith({
      sourceId: 'tbl',
      anchor: { row: 1, col: 0 },
      focus: { row: 1, col: 0 },
    })
    await tabPick(ctx, -1)
    expect(ctx.setTableRange).toHaveBeenLastCalledWith({
      sourceId: 'tbl',
      anchor: { row: 0, col: 0 },
      focus: { row: 0, col: 0 },
    })
    expect(tableStructure).not.toHaveBeenCalled()
  })

  it('in the last cell adds a row after the last one and picks its first cell', async () => {
    stub()
    const ctx = ctxAt(1, 1)
    await tabPick(ctx, 1)
    expect(tableStructure).toHaveBeenCalledWith({
      slideIndex: 0,
      sourceId: 'tbl',
      kind: 'insert-row',
      index: 1,
    })
    expect(ctx.applySlide).toHaveBeenCalledTimes(1)
    expect(ctx.setTableRange).toHaveBeenLastCalledWith({
      sourceId: 'tbl2',
      anchor: { row: 2, col: 0 },
      focus: { row: 2, col: 0 },
    })
  })

  it('Shift+Tab in the first cell stays where it is and adds nothing', async () => {
    stub()
    const ctx = ctxAt(0, 0)
    await tabPick(ctx, -1)
    expect(tableStructure).not.toHaveBeenCalled()
    expect(ctx.setTableRange).toHaveBeenCalledTimes(1)
  })

  it('two Tabs back to back in the last cell add one row and end in its second cell', async () => {
    stub()
    const ctx = ctxAt(1, 1)
    // the second press arrives before the row of the first has landed
    const first = tabPick(ctx, 1)
    const second = tabPick(ctx, 1)
    await Promise.all([first, second])
    expect(tableStructure).toHaveBeenCalledTimes(1)
    expect(ctx.setTableRange).toHaveBeenLastCalledWith({
      sourceId: 'tbl2',
      anchor: { row: 2, col: 1 },
      focus: { row: 2, col: 1 },
    })
  })

  it('a third Tab queued behind them goes on to add the next row', async () => {
    stub()
    const ctx = ctxAt(1, 1)
    await Promise.all([tabPick(ctx, 1), tabPick(ctx, 1), tabPick(ctx, 1)])
    // past the second cell of the new row, which is the last cell again
    expect(tableStructure).toHaveBeenCalledTimes(2)
    expect(tableStructure).toHaveBeenLastCalledWith({
      slideIndex: 0,
      sourceId: 'tbl2',
      kind: 'insert-row',
      index: 2,
    })
  })

  it('a Tab pressed after the others have landed reads the pick as it is now', async () => {
    stub()
    await tabPick(ctxAt(1, 1), 1)
    const later = ctxAt(0, 0)
    await tabPick(later, 1)
    expect(later.setTableRange).toHaveBeenLastCalledWith({
      sourceId: 'tbl',
      anchor: { row: 0, col: 1 },
      focus: { row: 0, col: 1 },
    })
    expect(tableStructure).toHaveBeenCalledTimes(1)
  })
})

describe('Tab while typing in a table cell', () => {
  afterEach(() => {
    tableStructure.mockClear()
    vi.unstubAllGlobals()
  })
  const editTableCell = vi.fn(async () => ({ nodes: [table] }))
  const stub = () => vi.stubGlobal('window', { slidesApi: { tableStructure, editTableCell } })
  const typingAt = (row: number, col: number) =>
    ({
      ...ctxAt(row, col),
      tableRange: null,
      editingCell: { sourceId: 'tbl', row, col },
    }) as ActionCtx

  it('two Tabs back to back in the last cell add one row and end in its second cell', async () => {
    stub()
    const ctx = typingAt(1, 1)
    // the editor is still up for the second press: it hands over the same text again
    const typed = [{ runs: [{ text: 'x' }] }] as never
    await Promise.all([navigateCell(ctx, typed, 1), navigateCell(ctx, typed, 1)])
    expect(tableStructure).toHaveBeenCalledTimes(1)
    expect(editTableCell).toHaveBeenCalledTimes(1)
    expect(ctx.setEditingCell).toHaveBeenLastCalledWith({ sourceId: 'tbl2', row: 2, col: 1 })
  })

  it('two Tabs back to back mid-table move two cells on', async () => {
    stub()
    const ctx = typingAt(0, 0)
    await Promise.all([navigateCell(ctx, null, 1), navigateCell(ctx, null, 1)])
    expect(tableStructure).not.toHaveBeenCalled()
    expect(ctx.setEditingCell).toHaveBeenLastCalledWith({ sourceId: 'tbl', row: 1, col: 0 })
  })

  it('one Tab in the last cell adds a row and enters its first cell', async () => {
    stub()
    const ctx = typingAt(1, 1)
    await navigateCell(ctx, null, 1)
    expect(ctx.setSelectedIds).toHaveBeenLastCalledWith(['tbl2'])
    expect(ctx.setEditingCell).toHaveBeenLastCalledWith({ sourceId: 'tbl2', row: 2, col: 0 })
  })
})
