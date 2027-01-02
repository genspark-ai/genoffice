import {
  ICommandService,
  IUndoRedoService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  RedoCommand,
  Univer,
  UndoCommand,
  UniverInstanceType,
} from '@univerjs/core'
import type { ICellData } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { IRenderManagerService } from '@univerjs/engine-render'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { pictureCellValue } from '@genoffice/xlsx-gateway/domain/cell-picture'
import type { WorkbookOperation } from '@genoffice/xlsx-gateway/domain/workbook-dsl'
import { NEVER } from 'rxjs'
import { afterEach, describe, expect, it } from 'vitest'

import { cellPicture, customWithPicture, setCellPicture } from '../src/renderer/cell-picture'
import { installCellPictures } from '../src/renderer/cell-picture-commands'
import { isBlankCell } from '../src/renderer/center-across'
import {
  captureJournalFlush,
  createEditJournal,
  journalSize,
  recordSetRangeValues,
  recordSheetRemove,
  recordStructuralOp,
  shownCellPictures,
  toSaveCellImageAdds,
  toSaveEdits,
} from '../src/renderer/edit-journal'
import { applyChangePlan, planFromOps } from '../src/renderer/op-executor'
import type { OpExecutorContext } from '../src/renderer/op-executor'
import {
  applyJournalOverlay,
  asOneUndoStep,
  journalRangeSnapshot,
} from '../src/renderer/univer-sync'
import type {
  LazyWorkbookState,
  UniverRuntime,
  UniverWorksheet,
} from '../src/renderer/univer-state'

const PNG = 'data:image/png;base64,iVBORw0KGgo='
const WPS = '=DISPIMG("ID_1",1)'
/// The file: names in A1:A4, and a picture beside three of them.
const FILE_PICTURES = [
  { id: '1', row: 0, column: 1 },
  { id: WPS, row: 1, column: 1 },
  { id: '2', row: 3, column: 1 },
]

let univer: Univer | null = null
afterEach(() => {
  univer?.dispose()
  univer = null
})

/// Univer with the app's own listeners around it (App.tsx), on a loaded file.
function open() {
  univer = new Univer({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: {} },
    logLevel: LogLevel.ERROR,
  })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  const cellData: Record<number, Record<number, ICellData>> = {}
  for (let row = 0; row < 4; row += 1) cellData[row] = { 0: { v: `r${row + 1}` } }
  for (const { id, row, column } of FILE_PICTURES) {
    cellData[row]![column] = { custom: customWithPicture({ xlsxLocked: false }, id)! }
  }
  cellData[3]![2] = { v: 'after' }
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1', 's2'],
    sheets: {
      s1: { id: 's1', name: 'One', rowCount: 20, columnCount: 10, cellData },
      s2: { id: 's2', name: 'Two', rowCount: 20, columnCount: 10 },
    },
  })
  const injector = univer.__getInjector()
  // nothing is drawn here; the app's own facade asks for it all the same
  injector.add([
    IRenderManagerService,
    { useValue: { created$: NEVER, disposed$: NEVER, getRenderById: () => null } as never },
  ])
  const api = FUniver.newAPI(univer)
  const commands = injector.get(ICommandService)
  injector.get(IUndoRedoService)
  injector.get(IUniverInstanceService).focusUnit('wb')
  const runtime = { univer, univerAPI: api } as unknown as UniverRuntime
  const journal = createEditJournal()
  const state = { editJournal: journal } as LazyWorkbookState
  let redraws = 0
  installCellPictures(runtime, () => {
    redraws += 1
  })
  commands.onCommandExecuted(({ id, params }) => {
    const given = params as {
      subUnitId: string
      range: never
      order: never
      cellValue: unknown
      from: { subUnitId: string }
      to: { subUnitId: string }
      fromRange: never
      toRange: never
    }
    if (id === 'sheet.mutation.reorder-range') {
      journalRangeSnapshot(runtime, state, given.subUnitId, given.range, given.order)
    } else if (id === 'sheet.mutation.move-range') {
      journalRangeSnapshot(runtime, state, given.from.subUnitId, given.fromRange)
      journalRangeSnapshot(runtime, state, given.to.subUnitId, given.toRange)
    } else if (id === 'sheet.mutation.set-range-values') {
      recordSetRangeValues(journal, given.subUnitId, given.cellValue)
    }
  })
  const workbook = api.getActiveWorkbook()!
  const sheet = (id: string) => workbook.getSheetBySheetId(id)!
  const inGrid = (id: string) => {
    const found: string[] = []
    for (let row = 0; row < 20; row += 1) {
      for (let column = 0; column < 10; column += 1) {
        const picture = cellPicture(sheet(id).getSheet().getCellRaw(row, column))
        if (picture) found.push(`${row}:${column} ${picture}`)
      }
    }
    return found
  }
  return {
    runtime,
    journal,
    worksheet: (id = 's1') => sheet(id) as unknown as UniverWorksheet,
    run: (id: string, params: object = {}) =>
      commands.executeCommand(id, { unitId: 'wb', subUnitId: 's1', ...params }),
    undo: () => commands.executeCommand(UndoCommand.id),
    redo: () => commands.executeCommand(RedoCommand.id),
    /// What the grid holds, which is also what the app draws and a save writes.
    pictures: (id = 's1') => {
      const grid = inGrid(id)
      const shown = shownCellPictures(journal, id, id === 's1' ? FILE_PICTURES : [])
      expect(shown.map((at) => `${at.row}:${at.column} ${at.id}`).sort()).toEqual(grid)
      return grid
    },
    redraws: () => redraws,
  }
}

const range = (startRow: number, endRow: number, startColumn: number, endColumn: number) => ({
  startRow,
  endRow,
  startColumn,
  endColumn,
})
const AS_OPENED = ['0:1 1', `1:1 ${WPS}`, '3:1 2']

describe('a picture in a cell goes where the cell goes', () => {
  const cases: [string, string, object, string[], string[]?][] = [
    [
      'sort',
      'sheet.command.reorder-range',
      { range: range(0, 3, 0, 1), order: { 0: 3, 1: 2, 2: 1, 3: 0 } },
      ['0:1 2', `2:1 ${WPS}`, '3:1 1'],
    ],
    [
      'drag onto another picture',
      'sheet.command.move-range',
      { fromRange: range(0, 0, 1, 1), toRange: range(1, 1, 1, 1) },
      ['1:1 1', '3:1 2'],
    ],
    [
      'move to another sheet',
      'sheet.command.move-range',
      {
        fromUnitId: 'wb',
        toUnitId: 'wb',
        fromSubUnitId: 's1',
        toSubUnitId: 's2',
        fromRange: range(0, 1, 0, 1),
        toRange: range(5, 6, 3, 4),
      },
      ['3:1 2'],
      ['5:4 1', `6:4 ${WPS}`],
    ],
    [
      'insert cells, shift down',
      'sheet.command.insert-range-move-down',
      { range: range(0, 0, 1, 1) },
      ['1:1 1', `2:1 ${WPS}`, '4:1 2'],
    ],
    [
      'insert cells, shift right',
      'sheet.command.insert-range-move-right',
      { range: range(0, 0, 0, 0) },
      ['0:2 1', `1:1 ${WPS}`, '3:1 2'],
    ],
    [
      'delete cells, shift up',
      'sheet.command.delete-range-move-up',
      { range: range(0, 0, 1, 1) },
      [`0:1 ${WPS}`, '2:1 2'],
    ],
    [
      'delete cells, shift left',
      'sheet.command.delete-range-move-left',
      { range: range(3, 3, 0, 0) },
      ['0:1 1', `1:1 ${WPS}`, '3:0 2'],
    ],
    [
      'clear contents',
      'sheet.command.clear-selection-content',
      { ranges: [range(0, 1, 1, 1)] },
      ['3:1 2'],
    ],
    ['clear all', 'sheet.command.clear-selection-all', { ranges: [range(0, 3, 1, 1)] }, []],
    [
      'type over it',
      'sheet.command.set-range-values',
      { range: range(0, 0, 1, 1), value: { v: 'text' } },
      [`1:1 ${WPS}`, '3:1 2'],
    ],
    [
      'type over it in the cell editor',
      'sheet.command.set-range-values',
      {
        range: range(0, 0, 1, 1),
        value: { v: 'text', f: null, custom: { xlsxLocked: false, xlsxPicture: '1' } },
      },
      [`1:1 ${WPS}`, '3:1 2'],
    ],
    [
      'format it',
      'sheet.command.set-range-values',
      { range: range(0, 0, 1, 1), value: { s: { bl: 1 } } },
      AS_OPENED,
    ],
    [
      'merge',
      'sheet.command.add-worksheet-merge',
      { selections: [range(0, 3, 1, 1)], defaultMerge: true },
      ['0:1 1'],
    ],
    [
      'merge with a picture before the text',
      'sheet.command.add-worksheet-merge',
      { selections: [range(2, 3, 1, 2)], defaultMerge: true },
      ['0:1 1', `1:1 ${WPS}`, '2:1 2'],
    ],
    [
      'merge with text before the picture',
      'sheet.command.add-worksheet-merge',
      { selections: [range(0, 0, 0, 1)], defaultMerge: true },
      [`1:1 ${WPS}`, '3:1 2'],
    ],
  ]
  it.each(cases)('%s, undo and redo', async (name, command, params, after, other = []) => {
    const book = open()
    expect(book.pictures()).toEqual(AS_OPENED)
    expect(await book.run(command, params)).toBe(true)
    expect(book.pictures()).toEqual(after)
    expect(book.pictures('s2')).toEqual(other)
    await book.undo()
    expect(book.pictures()).toEqual(AS_OPENED)
    expect(book.pictures('s2')).toEqual([])
    await book.redo()
    expect(book.pictures()).toEqual(after)
    expect(book.pictures('s2')).toEqual(other)
    // A format leaves every picture where it is.
    expect(book.redraws() > 0).toBe(name !== 'format it')
  })

  it('leaves nothing behind where a blank cell with a format takes its place', async () => {
    const book = open()
    await book.run('sheet.command.set-range-values', {
      range: range(2, 2, 1, 1),
      value: { s: { bl: 1 } },
    })
    await book.run('sheet.command.reorder-range', {
      range: range(0, 3, 0, 1),
      order: { 0: 2, 1: 1, 2: 0, 3: 3 },
    })
    expect(book.pictures()).toEqual([`1:1 ${WPS}`, '2:1 1', '3:1 2'])
    const edit = toSaveEdits(book.journal).find(({ row, column }) => row === 0 && column === 1)
    expect(edit).toMatchObject({ writeValue: true, value: null, style: { bold: true } })
  })

  it('saves each picture as its own kind of cell', async () => {
    const book = open()
    await book.run('sheet.command.reorder-range', {
      range: range(0, 3, 0, 1),
      order: { 0: 3, 1: 0, 2: 1, 3: 2 },
    })
    setCellPicture(book.worksheet(), 3, 1, PNG)
    const edits = toSaveEdits(book.journal).filter((edit) => edit.column === 1)
    expect(edits.map(({ row, value, formula }) => ({ row, value, formula }))).toEqual([
      { row: 0, value: pictureCellValue(2), formula: undefined },
      { row: 1, value: pictureCellValue(1), formula: undefined },
      { row: 2, value: null, formula: WPS },
      { row: 3, value: null, formula: undefined },
    ])
    expect(toSaveCellImageAdds(book.journal)).toEqual([
      { sheetId: 's1', row: 3, column: 1, mediaType: 'image/png', base64: 'iVBORw0KGgo=' },
    ])
    expect(journalSize(book.journal)).toBe(8)
  })

  it('counts as content, so a sort beside it offers to take it along', () => {
    expect(isBlankCell({ custom: customWithPicture(undefined, '1') })).toBe(false)
    expect(isBlankCell({ custom: { xlsxLocked: false } })).toBe(true)
  })

  it('keeps the protection of the cell it is put in, and of the one it leaves', () => {
    const book = open()
    const custom = () => book.worksheet().getSheet().getCellRaw(0, 1)?.custom
    setCellPicture(book.worksheet(), 0, 1, PNG)
    expect(custom()).toEqual({ xlsxLocked: false, xlsxPicture: PNG })
    setCellPicture(book.worksheet(), 0, 1, undefined)
    expect(custom()).toEqual({ xlsxLocked: false })
  })

  it('an edit, its picture and its undo are one step', async () => {
    const book = open()
    asOneUndoStep(book.runtime, () => {
      setCellPicture(book.worksheet(), 0, 1, undefined)
      setCellPicture(book.worksheet(), 2, 1, '1')
    })
    expect(book.pictures()).toEqual([`1:1 ${WPS}`, '2:1 1', '3:1 2'])
    await book.undo()
    expect(book.pictures()).toEqual(AS_OPENED)
  })

  it('is put back over a cell the file loads again', async () => {
    const book = open()
    await book.run('sheet.command.move-range', {
      fromRange: range(0, 0, 1, 1),
      toRange: range(2, 2, 1, 1),
    })
    const sheet = book.worksheet()
    // what a scroll back to these rows installs: the cells as the file has them
    setCellPicture(sheet, 2, 1, undefined)
    setCellPicture(sheet, 0, 1, '1')
    const journal = createEditJournal()
    journal.cells.set('s1', new Map(book.journal.cells.get('s1')))
    recordSetRangeValues(journal, 's1', {
      0: { 1: { v: null } },
      2: { 1: { custom: { xlsxPicture: '1' } } },
    })
    applyJournalOverlay(sheet, journal, range(0, 3, 0, 1))
    expect(book.pictures()).toEqual([`1:1 ${WPS}`, '2:1 1', '3:1 2'])
  })
})

describe('the assistant', () => {
  const apply = async (operation: WorkbookOperation) => {
    const book = open()
    const state = {
      editJournal: book.journal,
      flags: { preloadComplete: true },
      formulaMode: true,
      sheetPageBreaks: new Map([['s1', {}]]),
      file: { name: 'list.xlsx', sheets: [] },
    } as unknown as LazyWorkbookState
    const workbook = book.runtime.univerAPI.getActiveWorkbook()!
    const outcome = await applyChangePlan(planFromOps([operation], workbook, 'test'), {
      runtime: book.runtime,
      workbook,
      state,
      lazyWorkbookRef: { current: state },
      setMessage: () => undefined,
      setPendingEdits: () => undefined,
      queueChartDataSync: () => undefined,
    } as unknown as OpExecutorContext)
    expect(outcome).toEqual({ ok: true })
    return book
  }

  it('sorts a list together with its pictures, as one undo step', async () => {
    const book = await apply({
      op: 'sort_range',
      sheetId: 's1',
      range: 'A1:B4',
      byColumn: 'A',
      order: 'desc',
    })
    expect(book.pictures()).toEqual(['0:1 2', `2:1 ${WPS}`, '3:1 1'])
    expect(book.worksheet().getSheet().getCellRaw(0, 0)?.v).toBe('r4')
    await book.undo()
    expect(book.pictures()).toEqual(AS_OPENED)
  })

  it('copies a block together with its pictures', async () => {
    const book = await apply({
      op: 'copy_range',
      sheetId: 's1',
      source: 'A1:B2',
      target: 'D1',
    })
    expect(book.pictures()).toEqual(['0:1 1', '0:4 1', `1:1 ${WPS}`, `1:4 ${WPS}`, '3:1 2'])
    await book.undo()
    expect(book.pictures()).toEqual(AS_OPENED)
  })
})

describe('pictures in the journal', () => {
  const placed = (picture: string) => ({ 4: { 2: { custom: { xlsxPicture: picture } } } })

  it('follow inserted and deleted rows, the file’s and the placed ones', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 's1', placed(PNG))
    const rows = () => shownCellPictures(journal, 's1', FILE_PICTURES).map(({ row }) => row)
    recordStructuralOp(journal, 's1', { kind: 'insert-rows', index: 1, count: 2 })
    expect(rows()).toEqual([0, 3, 5, 6])
    recordStructuralOp(journal, 's1', { kind: 'remove-rows', index: 3, count: 3 })
    expect(rows()).toEqual([0, 3])
    expect(toSaveCellImageAdds(journal)).toMatchObject([{ row: 3, column: 2 }])
  })

  it('give way to what is written later, but not to a style', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 's1', placed('7'))
    recordSetRangeValues(journal, 's1', { 4: { 2: { s: { bl: 1 } } } })
    expect(shownCellPictures(journal, 's1', [])).toEqual([{ id: '7', row: 4, column: 2 }])
    recordSetRangeValues(journal, 's1', { 4: { 2: { v: 5 } } })
    expect(shownCellPictures(journal, 's1', [])).toEqual([])
    expect(toSaveEdits(journal)).toMatchObject([{ value: 5, style: { bold: true } }])
  })

  it('are not replayed by a save that keeps the session while the file lacks them', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 's1', placed('7'))
    expect(captureJournalFlush(journal)).not.toBeNull()
    recordSetRangeValues(journal, 's1', placed(PNG))
    expect(captureJournalFlush(journal)).toBeNull()
  })

  it('past the display cap keep their placeholder and are saved', () => {
    const journal = createEditJournal()
    const column = Object.fromEntries(
      Array.from({ length: 700 }, (_, row) => [
        row,
        { 1: { ...(row < 200 ? { v: '#VALUE!' } : {}), custom: { xlsxPicture: '7' } } },
      ]),
    )
    recordSetRangeValues(journal, 's1', column)
    const shown = shownCellPictures(journal, 's1', [])
    expect(shown.map(({ row }) => row)).toEqual(Array.from({ length: 500 }, (_, at) => at + 200))
    expect(toSaveEdits(journal).length).toBe(700)
  })

  it('are left out with a removed sheet', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 's1', placed(PNG))
    recordSheetRemove(journal, 's1')
    expect(toSaveCellImageAdds(journal)).toEqual([])
  })
})
