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
import { FUniver } from '@univerjs/core/facade'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { afterEach, describe, expect, it } from 'vitest'

import { installDeletedLineInfo } from '../src/renderer/deleted-line-info'
import type { UniverRuntime } from '../src/renderer/univer-state'

let univer: Univer | null = null
afterEach(() => {
  univer?.dispose()
  univer = null
})

/** Row 4 is tall, rows 6 and 7 are hidden. Column C is wide, column E is hidden. */
function workbook() {
  univer = new Univer({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: {} },
    logLevel: LogLevel.ERROR,
  })
  univer.registerPlugin(UniverSheetsPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        name: 'Data',
        rowCount: 20,
        columnCount: 10,
        rowData: { 3: { h: 60 }, 5: { hd: 1 }, 6: { hd: 1 } },
        columnData: { 2: { w: 200 }, 4: { hd: 1 } },
      },
    },
  })
  const api = FUniver.newAPI(univer)
  const injector = (
    univer as unknown as { __getInjector(): { get<T>(token: unknown): T } }
  ).__getInjector()
  injector.get(IUndoRedoService)
  injector.get<IUniverInstanceService>(IUniverInstanceService).focusUnit('wb')
  installDeletedLineInfo({ univer, univerAPI: api } as unknown as UniverRuntime)
  const commands = injector.get<ICommandService>(ICommandService)
  const sheet = api.getActiveWorkbook()!.getActiveSheet()
  const model = sheet.getSheet()
  return {
    sheet,
    undo: () => commands.executeCommand(UndoCommand.id),
    redo: () => commands.executeCommand(RedoCommand.id),
    rows: () => Array.from({ length: 9 }, (_, row) => model.getRowRawVisible(row)),
    heights: () => Array.from({ length: 9 }, (_, row) => model.getRowHeight(row)),
    columns: () => Array.from({ length: 7 }, (_, column) => model.getColVisible(column)),
    widths: () => Array.from({ length: 7 }, (_, column) => model.getColumnWidth(column)),
  }
}

describe('undoing a deletion', () => {
  it('gives heights and hidden rows back to the rows that had them', async () => {
    const { sheet, undo, redo, rows, heights } = workbook()
    const before = [rows(), heights()]
    sheet.deleteRows(1, 6)
    await undo()
    expect([rows(), heights()]).toEqual(before)
    await redo()
    await undo()
    expect([rows(), heights()]).toEqual(before)
  })

  it('gives widths and hidden columns back to the columns that had them', async () => {
    const { sheet, undo, columns, widths } = workbook()
    const before = [columns(), widths()]
    sheet.deleteColumns(1, 5)
    await undo()
    expect([columns(), widths()]).toEqual(before)
  })
})
