import { afterEach, describe, expect, it } from 'vitest'

import {
  applyCellImageClear,
  cellImageClearMutations,
  cellValueCover,
  rangesCover,
  type CellImageClearHost,
  type CellImageClearParams,
} from '../src/renderer/cell-image-clear'
import {
  cellImageAddAt,
  cellImageClearTargets,
  createEditJournal,
  fileCellImageAt,
  journalSize,
  recordCellImageAdd,
  recordSheetRemove,
  recordStructuralOp,
  setCellImagesCleared,
  shownCellImages,
  toSaveCellImageAdds,
  toSaveCellImageRemovals,
  type EditJournal,
} from '../src/renderer/edit-journal'
import { CELL_IMAGE_CLEAR_MUTATION, carriableSuffix } from '../src/renderer/undo-carry'
import { journalSuppression, type LazyWorkbookState } from '../src/renderer/univer-state'

const PNG = 'data:image/png;base64,iVBORw0KGgo='
const FILE_IMAGES = [
  { id: 'file-a', row: 2, column: 1 },
  { id: 'file-b', row: 5, column: 3 },
]

function embed(journal: EditJournal, row: number, column: number, sheetId = 's1'): void {
  recordCellImageAdd(journal, { sheetId, row, column, mediaType: 'image/png', dataUrl: PNG })
}

function clear(
  journal: EditJournal,
  covers: (row: number, column: number) => boolean,
  fileImages = FILE_IMAGES,
) {
  const targets = cellImageClearTargets(journal, 's1', fileImages, covers)
  if (targets) setCellImagesCleared(journal, 's1', targets, true)
  return targets
}

const cell = (row: number, column: number) => (r: number, c: number) => r === row && c === column

describe('clearing a cell takes its picture', () => {
  it('a session picture stops showing and saving, and comes back on undo', () => {
    const journal = createEditJournal()
    embed(journal, 4, 2)
    const targets = clear(journal, cell(4, 2), [])
    expect(targets).toEqual({ adds: [{ row: 4, column: 2 }], files: [] })
    expect(shownCellImages(journal, 's1', [])).toEqual([])
    expect(cellImageAddAt(journal, 's1', 4, 2)).toBeUndefined()
    expect(toSaveCellImageAdds(journal)).toEqual([])
    expect(journalSize(journal)).toBe(0)

    setCellImagesCleared(journal, 's1', targets!, false)
    expect(shownCellImages(journal, 's1', [])).toHaveLength(1)
    expect(toSaveCellImageAdds(journal)).toHaveLength(1)
    expect(journal.cellImageAdds[0]).not.toHaveProperty('cleared')
    expect(journalSize(journal)).toBe(1)
  })

  it('a file picture is recorded for the save and comes back on undo', () => {
    const journal = createEditJournal()
    const targets = clear(journal, cell(2, 1))
    expect(targets).toEqual({ adds: [], files: ['2:1'] })
    expect(shownCellImages(journal, 's1', FILE_IMAGES)).toEqual([
      { id: 'file-b', row: 5, column: 3 },
    ])
    expect(fileCellImageAt(journal, 's1', FILE_IMAGES, 2, 1)).toBeUndefined()
    expect(toSaveCellImageRemovals(journal)).toEqual([{ sheetId: 's1', row: 2, column: 1 }])
    expect(journalSize(journal)).toBe(1)

    setCellImagesCleared(journal, 's1', targets!, false)
    expect(shownCellImages(journal, 's1', FILE_IMAGES)).toHaveLength(2)
    expect(toSaveCellImageRemovals(journal)).toEqual([])
    expect(journalSize(journal)).toBe(0)
  })

  it('a range takes every picture inside it and leaves the rest', () => {
    const journal = createEditJournal()
    embed(journal, 3, 1)
    embed(journal, 9, 9)
    const targets = clear(
      journal,
      rangesCover([{ startRow: 2, endRow: 3, startColumn: 0, endColumn: 4 }]),
    )
    expect(targets).toEqual({ adds: [{ row: 3, column: 1 }], files: ['2:1'] })
    expect(shownCellImages(journal, 's1', FILE_IMAGES).map((image) => image.id)).toEqual([
      'file-b',
      'session-9-9',
    ])
  })

  it('finds nothing in cells without a picture, or whose picture is already gone', () => {
    const journal = createEditJournal()
    expect(clear(journal, cell(0, 0))).toBeNull()
    clear(journal, cell(2, 1))
    expect(clear(journal, cell(2, 1))).toBeNull()
  })

  it('a cleared file picture follows row inserts and goes with its deleted row', () => {
    const journal = createEditJournal()
    clear(journal, cell(2, 1))
    recordStructuralOp(journal, 's1', { kind: 'insert-rows', index: 0, count: 2 })
    expect(toSaveCellImageRemovals(journal)).toEqual([{ sheetId: 's1', row: 4, column: 1 }])
    expect(shownCellImages(journal, 's1', FILE_IMAGES)).toEqual([
      { id: 'file-b', row: 7, column: 3 },
    ])
    expect(fileCellImageAt(journal, 's1', FILE_IMAGES, 7, 3)?.id).toBe('file-b')

    recordStructuralOp(journal, 's1', { kind: 'remove-rows', index: 4, count: 1 })
    expect(toSaveCellImageRemovals(journal)).toEqual([])
  })

  it('a file picture is cleared at the cell it moved to', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 's1', { kind: 'insert-cols', index: 0, count: 1 })
    expect(clear(journal, cell(2, 1))).toBeNull()
    expect(clear(journal, cell(2, 2))).toEqual({ adds: [], files: ['2:1'] })
    expect(toSaveCellImageRemovals(journal)).toEqual([{ sheetId: 's1', row: 2, column: 2 }])
  })

  it('a new picture on a cleared file cell saves the removal and the addition', () => {
    const journal = createEditJournal()
    clear(journal, cell(2, 1))
    embed(journal, 2, 1)
    expect(shownCellImages(journal, 's1', FILE_IMAGES).map((image) => image.id)).toEqual([
      'file-b',
      'session-2-1',
    ])
    expect(toSaveCellImageRemovals(journal)).toEqual([{ sheetId: 's1', row: 2, column: 1 }])
    expect(toSaveCellImageAdds(journal)).toHaveLength(1)

    // Clearing again takes the new picture; undoing that leaves the file one gone.
    const again = clear(journal, cell(2, 1))
    expect(again).toEqual({ adds: [{ row: 2, column: 1 }], files: [] })
    setCellImagesCleared(journal, 's1', again!, false)
    expect(toSaveCellImageRemovals(journal)).toHaveLength(1)
    expect(toSaveCellImageAdds(journal)).toHaveLength(1)
  })

  it('a cleared session picture keeps its place through a row insert', () => {
    const journal = createEditJournal()
    embed(journal, 4, 2)
    clear(journal, cell(4, 2), [])
    recordStructuralOp(journal, 's1', { kind: 'insert-rows', index: 0, count: 1 })
    setCellImagesCleared(journal, 's1', { adds: [{ row: 5, column: 2 }], files: [] }, false)
    expect(shownCellImages(journal, 's1', [])).toEqual([
      { id: 'session-5-2', row: 5, column: 2, dataUrl: PNG },
    ])
  })

  it('skips removals on a removed sheet', () => {
    const journal = createEditJournal()
    clear(journal, cell(2, 1))
    recordSheetRemove(journal, 's1')
    expect(toSaveCellImageRemovals(journal)).toEqual([])
    expect(journalSize(journal)).toBe(1) // the sheet removal itself
  })
})

describe('cell picture clear mutation', () => {
  afterEach(() => {
    journalSuppression.active = false
  })

  function makeHost() {
    const journal = createEditJournal()
    const state = {
      file: { sha256: 'abc', sheets: [{ id: 's1', cellImages: FILE_IMAGES }] },
      editJournal: journal,
    } as unknown as LazyWorkbookState
    let changes = 0
    const host: CellImageClearHost = {
      state: () => state,
      changed: () => {
        changes += 1
      },
    }
    return { host, journal, changes: () => changes }
  }

  it('reads content writes from a set-range-values matrix', () => {
    const covers = cellValueCover({
      1: { 1: null, 2: { s: 'style-1' }, 3: { v: 'text' }, 4: { f: '=A1' }, 5: { v: null } },
    })
    expect(covers(1, 1)).toBe(true)
    expect(covers(1, 2)).toBe(false)
    expect(covers(1, 3)).toBe(true)
    expect(covers(1, 4)).toBe(true)
    expect(covers(1, 5)).toBe(true)
    expect(covers(1, 6)).toBe(false)
    expect(covers(2, 1)).toBe(false)
  })

  it('pairs a clear with its restore and applies both', () => {
    const { host, journal, changes } = makeHost()
    embed(journal, 5, 3)
    embed(journal, 0, 0)
    const { redos, undos } = cellImageClearMutations(host, 'file-abc', 's1', cell(5, 3))
    expect(redos).toEqual([
      {
        id: CELL_IMAGE_CLEAR_MUTATION,
        params: {
          unitId: 'file-abc',
          subUnitId: 's1',
          adds: [{ row: 5, column: 3 }],
          files: ['5:3'],
          cleared: true,
        },
      },
    ])
    expect(undos[0]?.params).toMatchObject({ cleared: false, files: ['5:3'] })
    // Nothing moves until the command runs the mutation.
    expect(journalSize(journal)).toBe(2)

    applyCellImageClear(host, redos[0]!.params as CellImageClearParams)
    expect(shownCellImages(journal, 's1', FILE_IMAGES).map((image) => image.id)).toEqual([
      'file-a',
      'session-0-0',
    ])
    expect(changes()).toBe(1)

    applyCellImageClear(host, undos[0]!.params as CellImageClearParams)
    expect(shownCellImages(journal, 's1', FILE_IMAGES).map((image) => image.id)).toEqual([
      'file-a',
      'session-5-3',
      'session-0-0',
    ])
    expect(toSaveCellImageRemovals(journal)).toEqual([])
  })

  it('adds nothing for cells without pictures, another workbook, or a load in progress', () => {
    const { host } = makeHost()
    const empty = { redos: [], undos: [] }
    expect(cellImageClearMutations(host, 'file-abc', 's1', cell(0, 0))).toEqual(empty)
    expect(cellImageClearMutations(host, 'file-other', 's1', cell(2, 1))).toEqual(empty)
    journalSuppression.active = true
    expect(cellImageClearMutations(host, 'file-abc', 's1', cell(2, 1))).toEqual(empty)
  })

  it('ignores a step recorded against another workbook', () => {
    const { host, journal, changes } = makeHost()
    applyCellImageClear(host, {
      unitId: 'file-old',
      subUnitId: 's1',
      adds: [],
      files: ['2:1'],
      cleared: true,
    })
    expect(journalSize(journal)).toBe(0)
    expect(changes()).toBe(0)
  })

  it('is not carried across a save', () => {
    const step = {
      unitID: 'file-abc',
      undoMutations: [{ id: 'sheet.mutation.set-range-values' }, { id: CELL_IMAGE_CLEAR_MUTATION }],
      redoMutations: [{ id: 'sheet.mutation.set-range-values' }, { id: CELL_IMAGE_CLEAR_MUTATION }],
    }
    const later = {
      unitID: 'file-abc',
      undoMutations: [{ id: 'sheet.mutation.set-range-values' }],
      redoMutations: [{ id: 'sheet.mutation.set-range-values' }],
    }
    expect(carriableSuffix([step, later])).toEqual([later])
  })
})
