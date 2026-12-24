import { describe, expect, it } from 'vitest'

import type { LazyWorkbookState } from '../src/renderer/univer-state'
import {
  fullyLoadedSheetIds,
  markSheetPreloaded,
  preloadSheetNext,
  sheetFullyLoaded,
  sheetsToPreload,
} from '../src/renderer/univer-sync'

function state(preloadComplete = false): LazyWorkbookState {
  return {
    file: { sheets: [{ id: 'file-sheet', rowCount: 10, columnCount: 5 }] },
    flags: { preloadComplete, preloadRunning: false },
    loadedRanges: new Map([
      ['file-sheet', { startRow: 0, endRow: 9, startColumn: 0, endColumn: 4 }],
    ]),
    streamAliases: new Map([['copy', 'file-sheet']]),
    editJournal: { structuralOps: new Map() },
  } as unknown as LazyWorkbookState
}

describe('whether a sheet has every cell in the model', () => {
  it('is true for every sheet of a fully loaded workbook', () => {
    expect(sheetFullyLoaded(state(true), 'file-sheet')).toBe(true)
    expect(sheetFullyLoaded(state(true), 'copy')).toBe(true)
  })

  it('is true for a sheet added this session: nothing streams into it', () => {
    expect(sheetFullyLoaded(state(), 'added')).toBe(true)
  })

  it('is false for a copy that still streams its source', () => {
    expect(sheetFullyLoaded(state(), 'copy')).toBe(false)
  })

  it('is false for a file sheet no preload installed, whatever the viewport covered', () => {
    expect(sheetFullyLoaded(state(), 'file-sheet')).toBe(false)
  })
})

describe('a sheet a preload installed', () => {
  it('is fully loaded until its loaded range is dropped or outgrown', () => {
    const book = state()
    markSheetPreloaded(book, 'file-sheet')
    expect(sheetFullyLoaded(book, 'file-sheet')).toBe(true)
    expect(fullyLoadedSheetIds(book)).toEqual(['file-sheet'])

    // only dropped: the cells are still there and still count
    book.loadedRanges.delete('file-sheet')
    expect(sheetFullyLoaded(book, 'file-sheet')).toBe(false)
    expect(fullyLoadedSheetIds(book)).toEqual(['file-sheet'])
    // a window recorded over the dropped range evicted nothing
    book.loadedRanges.set('file-sheet', { startRow: 0, endRow: 4, startColumn: 0, endColumn: 4 })
    expect(sheetFullyLoaded(book, 'file-sheet')).toBe(false)
    expect(fullyLoadedSheetIds(book)).toEqual(['file-sheet'])
  })

  it('tells the one waiting for it', async () => {
    const book = state()
    let told = false
    const waiting = preloadSheetNext(book, 'file-sheet').then(() => (told = true))
    await Promise.resolve()
    expect(told).toBe(false)
    markSheetPreloaded(book, 'file-sheet')
    await waiting
    expect(told).toBe(true)
  })
})

describe('the order a preload takes the sheets in', () => {
  const book = (): LazyWorkbookState =>
    ({
      ...state(),
      file: { sheets: ['a', 'b', 'c', 'd'].map((id) => ({ id, rowCount: 1, columnCount: 1 })) },
      loadedRanges: new Map(),
    }) as unknown as LazyWorkbookState
  const ids = (sheets: Iterable<{ id: string }>): string[] => [...sheets].map((sheet) => sheet.id)

  it('is file order, or the one sheet asked for', () => {
    expect(ids(sheetsToPreload(book(), undefined))).toEqual(['a', 'b', 'c', 'd'])
    expect(ids(sheetsToPreload(book(), 'c'))).toEqual(['c'])
    expect(ids(sheetsToPreload(book(), 'missing'))).toEqual([])
  })

  it('takes a sheet asked for meanwhile next, and every sheet once', () => {
    const streamed = book()
    const order: string[] = []
    for (const sheet of sheetsToPreload(streamed, undefined)) {
      order.push(sheet.id)
      if (sheet.id === 'a') void preloadSheetNext(streamed, 'd')
    }
    expect(order).toEqual(['a', 'd', 'b', 'c'])
  })
})
