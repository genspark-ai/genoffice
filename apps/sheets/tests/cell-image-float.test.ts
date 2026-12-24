import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { ICommandService, IUndoRedoService } from '@univerjs/core'

import {
  cellHoldsPicture,
  cellSpanBox,
  floatCellPicture,
  pictureBoxInCell,
} from '../src/renderer/cell-image-float'
import {
  createEditJournal,
  journalSize,
  recordCellImageAdd,
  shownCellImages,
  toSaveCellImageRemovals,
  toSaveVisualAdds,
} from '../src/renderer/edit-journal'
import type { LazyWorkbookState } from '../src/renderer/univer-state'
import type { VisualArrangeContext } from '../src/renderer/visual-arrange-actions'
import type { SheetMetrics } from '../src/renderer/visual-geometry'

const PNG = 'data:image/png;base64,iVBORw0KGgo='
const EMU = 9525

const metrics: SheetMetrics = {
  columnWidth: () => 100,
  rowHeight: () => 40,
  maxColumn: 16383,
  maxRow: 1048575,
}

type UndoHandler = (
  accessor: unknown,
  params?: { token: number; direction: 'undo' | 'redo' },
) => boolean

function makeHarness(options: { merge?: boolean; media?: string } = {}) {
  const messages: string[] = []
  const pending: number[] = []
  const refreshes: string[] = []
  const undoStack: { undoMutations: { params: unknown }[] }[] = []
  let undoHandler: UndoHandler | null = null
  const worksheet = {
    getSheetId: () => 'sheet-1',
    getColumnWidth: () => 100,
    getRowHeight: () => 40,
    getMaxColumns: () => 26,
    getMaxRows: () => 100,
    getSheet: () => ({ getConfig: () => ({ defaultColumnWidth: 100, defaultRowHeight: 40 }) }),
    getCellMergeData: () =>
      options.merge
        ? { getRange: () => ({ startRow: 2, endRow: 3, startColumn: 1, endColumn: 2 }) }
        : undefined,
  }
  const univerAPI = {
    getActiveWorkbook: () => ({
      getId: () => 'wb',
      getActiveSheet: () => worksheet,
      getActiveCell: () => ({ getRow: () => 2, getColumn: () => 1 }),
    }),
  }
  const services = new Map<unknown, unknown>([
    [
      ICommandService,
      {
        registerCommand: (command: { handler: UndoHandler }) => {
          undoHandler = command.handler
          return { dispose() {} }
        },
      },
    ],
    [
      IUndoRedoService,
      { pushUndoRedo: (item: (typeof undoStack)[number]) => undoStack.push(item) },
    ],
  ])
  const editJournal = createEditJournal()
  const state = {
    editJournal,
    file: {
      sessionId: 's',
      visuals: [],
      sheets: [{ id: 'sheet-1', cellImages: [{ id: 'cell-image-0', row: 2, column: 1 }] }],
    },
  } as unknown as LazyWorkbookState
  const ctx = {
    univerRef: {
      current: {
        univerAPI,
        univer: { __getInjector: () => ({ get: (token: unknown) => services.get(token) }) },
      },
    },
    lazyWorkbookRef: { current: state },
    shapeEditRef: { current: () => {} },
    setMessage: (message: string) => messages.push(message),
    refreshLazyVisuals: () => refreshes.push('visuals'),
    setPendingEdits: (count: number) => pending.push(count),
    openDialog: () => {},
    resyncChart: () => {},
    refreshCellImages: () => refreshes.push('cells'),
    viewImage: () => {},
  } as unknown as VisualArrangeContext
  const readWorkbookMedia = vi.fn(async () => ({
    mediaType: options.media ?? 'image/png',
    base64: 'iVBORw0KGgo=',
  }))
  vi.stubGlobal('window', { desktopApi: { readWorkbookMedia } })
  const runUndo = (direction: 'undo' | 'redo') => {
    const step = undoStack[undoStack.length - 1]?.undoMutations[0]?.params as { token: number }
    return undoHandler?.(null, { token: step.token, direction })
  }
  return {
    ctx,
    state,
    editJournal,
    messages,
    pending,
    refreshes,
    undoStack,
    runUndo,
    readWorkbookMedia,
  }
}

function stubImageSize(width: number, height: number): void {
  vi.stubGlobal(
    'Image',
    class {
      naturalWidth = width
      naturalHeight = height
      onload: (() => void) | null = null
      set src(_value: string) {
        queueMicrotask(() => this.onload?.())
      }
    },
  )
}

beforeEach(() => stubImageSize(50, 20))
afterEach(() => vi.unstubAllGlobals())

describe('picture box inside a cell', () => {
  const cell = { x: 100, y: 80, width: 100, height: 40 }

  it('keeps a small picture at its own size, centered', () => {
    expect(pictureBoxInCell(cell, { width: 50, height: 20 })).toEqual({
      x: 125,
      y: 90,
      width: 50,
      height: 20,
    })
  })

  it('shrinks a large picture to fit, keeping its proportions', () => {
    expect(pictureBoxInCell(cell, { width: 400, height: 400 })).toEqual({
      x: 130,
      y: 80,
      width: 40,
      height: 40,
    })
    expect(pictureBoxInCell(cell, { width: 1000, height: 100 })).toEqual({
      x: 100,
      y: 95,
      width: 100,
      height: 10,
    })
  })

  it('fills the cell when the picture has no measurable size', () => {
    expect(pictureBoxInCell(cell, { width: 0, height: 0 })).toEqual(cell)
  })

  it('spans every row and column of a merged cell', () => {
    expect(cellSpanBox({ startRow: 2, endRow: 3, startColumn: 1, endColumn: 2 }, metrics)).toEqual({
      x: 100,
      y: 80,
      width: 200,
      height: 80,
    })
  })
})

describe('convert a cell picture to a floating picture', () => {
  it('takes a file picture out of its cell and floats it over the same spot', async () => {
    const { ctx, state, editJournal, pending, refreshes, undoStack, readWorkbookMedia } =
      makeHarness()
    expect(cellHoldsPicture(state, 'sheet-1', 2, 1)).toBe(true)
    await floatCellPicture(ctx)
    expect(readWorkbookMedia).toHaveBeenCalledWith({ sessionId: 's', visualId: 'cell-image-0' })
    expect(cellHoldsPicture(state, 'sheet-1', 2, 1)).toBe(false)
    expect(shownCellImages(editJournal, 'sheet-1', state.file.sheets[0]!.cellImages)).toEqual([])
    expect(toSaveCellImageRemovals(editJournal)).toEqual([
      { sheetId: 'sheet-1', row: 2, column: 1 },
    ])
    expect(editJournal.visualAdds).toHaveLength(1)
    expect(editJournal.visualAdds[0]).toMatchObject({
      sheetId: 'sheet-1',
      kind: 'image',
      mediaType: 'image/png',
      mediaDataUrl: PNG,
      anchor: {
        fromRow: 2,
        fromColumn: 1,
        fromRowOffset: 10 * EMU,
        fromColumnOffset: 25 * EMU,
        toRow: 2,
        toColumn: 1,
        toRowOffset: 30 * EMU,
        toColumnOffset: 75 * EMU,
      },
    })
    expect(toSaveVisualAdds(editJournal)).toHaveLength(1)
    expect(journalSize(editJournal)).toBe(2)
    expect(pending.at(-1)).toBe(2)
    expect(refreshes).toEqual(['visuals', 'cells'])
    expect(undoStack).toHaveLength(1)
  })

  it('undo puts the picture back in the cell; redo floats it again', async () => {
    const { ctx, state, editJournal, pending, runUndo } = makeHarness()
    await floatCellPicture(ctx)
    const floating = editJournal.visualAdds[0]
    expect(runUndo('undo')).toBe(true)
    expect(editJournal.visualAdds).toHaveLength(0)
    expect(toSaveCellImageRemovals(editJournal)).toEqual([])
    expect(cellHoldsPicture(state, 'sheet-1', 2, 1)).toBe(true)
    expect(pending.at(-1)).toBe(0)
    expect(runUndo('redo')).toBe(true)
    expect(editJournal.visualAdds).toEqual([floating])
    expect(cellHoldsPicture(state, 'sheet-1', 2, 1)).toBe(false)
  })

  it('moves a session embed without a media round trip, and undo restores it', async () => {
    const { ctx, state, editJournal, runUndo, readWorkbookMedia } = makeHarness()
    const embed = {
      sheetId: 'sheet-1',
      row: 2,
      column: 1,
      mediaType: 'image/jpeg' as const,
      dataUrl: 'data:image/jpeg;base64,/9j/4AAQ',
    }
    recordCellImageAdd(editJournal, embed)
    await floatCellPicture(ctx)
    expect(readWorkbookMedia).not.toHaveBeenCalled()
    expect(editJournal.visualAdds[0]).toMatchObject({
      mediaType: 'image/jpeg',
      mediaDataUrl: embed.dataUrl,
    })
    // The file picture under the embed goes too: the cell ends up empty.
    expect(cellHoldsPicture(state, 'sheet-1', 2, 1)).toBe(false)
    expect(journalSize(editJournal)).toBe(2)
    runUndo('undo')
    expect(editJournal.cellImageAdds).toEqual([embed])
    expect(toSaveCellImageRemovals(editJournal)).toEqual([])
  })

  it('does not float a picture that was replaced while its bytes were read', async () => {
    const { ctx, editJournal, undoStack } = makeHarness()
    const replacement = {
      sheetId: 'sheet-1',
      row: 2,
      column: 1,
      mediaType: 'image/png' as const,
      dataUrl: 'data:image/png;base64,iVBORw0KGgoAAAA=',
    }
    const converting = floatCellPicture(ctx)
    recordCellImageAdd(editJournal, replacement)
    await converting
    expect(editJournal.visualAdds).toHaveLength(0)
    expect(editJournal.cellImageAdds).toEqual([replacement])
    expect(undoStack).toHaveLength(0)
  })

  it('fits the picture inside a merged cell', async () => {
    stubImageSize(400, 400)
    const { ctx, editJournal } = makeHarness({ merge: true })
    await floatCellPicture(ctx)
    expect(editJournal.visualAdds[0]?.anchor).toMatchObject({
      fromRow: 2,
      fromColumn: 1,
      fromRowOffset: 0,
      fromColumnOffset: 60 * EMU,
    })
  })

  it('leaves a picture the save cannot write as a floating one in its cell', async () => {
    const { ctx, state, editJournal, messages, undoStack } = makeHarness({ media: 'image/bmp' })
    await floatCellPicture(ctx)
    expect(messages).toHaveLength(1)
    expect(editJournal.visualAdds).toHaveLength(0)
    expect(cellHoldsPicture(state, 'sheet-1', 2, 1)).toBe(true)
    expect(undoStack).toHaveLength(0)
  })

  it('does nothing on a cell without a picture', async () => {
    const { ctx, state, editJournal, undoStack, readWorkbookMedia } = makeHarness()
    ;(state.file.sheets[0] as { cellImages: unknown[] }).cellImages = []
    await floatCellPicture(ctx)
    expect(readWorkbookMedia).not.toHaveBeenCalled()
    expect(editJournal.visualAdds).toHaveLength(0)
    expect(undoStack).toHaveLength(0)
  })
})
