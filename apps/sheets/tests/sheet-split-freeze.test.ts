// @vitest-environment jsdom
import {
  CommandType,
  Direction,
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  RANGE_TYPE,
  Univer,
  type IRange,
} from '@univerjs/core'
import {
  InsertRowCommand,
  RemoveRowCommand,
  SetFrozenMutation,
  SetFrozenMutationFactory,
  SheetInterceptorService,
  UniverSheetsPlugin,
} from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { FWorksheet } from '@univerjs/sheets/facade'
import { FUniver } from '@univerjs/core/lib/facade'
import { afterEach, describe, expect, it } from 'vitest'

import { SET_FROZEN_MUTATION } from '../src/renderer/app-constants'
import { installSplit, isViewSplit, type SplitController } from '../src/renderer/sheet-split'
import type { UniverRuntime } from '../src/renderer/univer-state'

/// Split, then edit rows before the split line, against a real Univer: a real
/// UniverSheetsPlugin, workbook, command service and undo stack. Two pieces of
/// sheets-ui, which needs a canvas to boot, are stood in for: the window's
/// visible range, and the freeze controller's interceptor that moves the
/// frozen block when rows are inserted or removed before it (the same
/// arithmetic, producing the same unmarked set-frozen mutations and undo).
const UNIT_ID = 'split-freeze-wb'
const SHEET_ID = 'split-freeze-sheet'

interface Freeze {
  startRow: number
  startColumn: number
  ySplit: number
  xSplit: number
}

function boot() {
  const univer = new Univer({
    logLevel: LogLevel.SILENT,
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: {} },
  })
  univer.registerPlugin(UniverSheetsPlugin)
  const univerAPI = FUniver.newAPI(univer)
  univerAPI.createWorkbook({
    id: UNIT_ID,
    name: 'split',
    sheetOrder: [SHEET_ID],
    sheets: { [SHEET_ID]: { id: SHEET_ID, name: 'Sheet1', rowCount: 1000, columnCount: 26 } },
  })
  const injector = univer.__getInjector()
  // undo and redo act on the focused workbook, as the app's is
  injector.get(IUniverInstanceService).focusUnit(UNIT_ID)
  const commandService = injector.get(ICommandService)
  commandService.registerCommand({
    id: 'sheet.operation.set-scroll',
    type: CommandType.OPERATION,
    handler: () => true,
  })
  const worksheet = univerAPI.getActiveWorkbook()!.getActiveSheet()!
  const freezeNow = (): Freeze => {
    const { startRow, startColumn, ySplit, xSplit } = worksheet.getSheet().getFreeze()
    return { startRow, startColumn, ySplit, xSplit }
  }
  // sheets-ui's HeaderFreezeRenderController, for rows
  injector.get(SheetInterceptorService).interceptCommand({
    getMutations: (command: { id: string; params?: unknown }) => {
      const empty = { redos: [], undos: [] }
      const freeze = freezeNow()
      const move = (next: Freeze) => {
        const redo = { ...next, unitId: UNIT_ID, subUnitId: SHEET_ID, resetScroll: false }
        const undo = SetFrozenMutationFactory(injector, redo)
        return {
          redos: [{ id: SetFrozenMutation.id, params: redo }],
          undos: [{ id: SetFrozenMutation.id, params: undo }],
        }
      }
      const range = (command.params as { range?: IRange } | undefined)?.range
      if (!range || freeze.startRow <= 0) return empty
      if (command.id === InsertRowCommand.id && range.startRow < freeze.startRow) {
        const count = range.endRow - range.startRow + 1
        return move({
          ...freeze,
          startRow: freeze.startRow + count,
          ySplit: freeze.ySplit + count,
        })
      }
      if (command.id === RemoveRowCommand.id && range.startRow < freeze.startRow) {
        const count = Math.min(freeze.startRow, range.endRow + 1) - range.startRow
        return move({
          ...freeze,
          startRow: Math.max(1, freeze.startRow - count),
          ySplit: Math.max(1, freeze.ySplit - count),
        })
      }
      return empty
    },
  })
  // what the edit journal would save: every freeze not marked as a split,
  // exactly as App.tsx records page setup from the mutation
  const journal: { frozenRows: number; frozenColumns: number }[] = []
  univerAPI.onCommandExecuted((command: { id?: string; params?: unknown }) => {
    if (command.id !== SET_FROZEN_MUTATION || isViewSplit(command.params)) return
    const params = command.params as Freeze
    journal.push({ frozenRows: params.ySplit, frozenColumns: params.xSplit })
  })
  const states: boolean[] = []
  const split = installSplit({ univer, univerAPI } as unknown as UniverRuntime, (on) =>
    states.push(on),
  )
  disposers.push(() => {
    split.dispose()
    univer.dispose()
  })
  return { univerAPI, worksheet, freezeNow, journal, states, split }
}

const disposers: (() => void)[] = []
afterEach(() => {
  for (const dispose of disposers.splice(0)) dispose()
})

// the window shows rows 1..30 and columns A..P, as on a fresh sheet
const proto = FWorksheet.prototype as unknown as { getVisibleRange?: () => IRange }
if (!proto.getVisibleRange) {
  proto.getVisibleRange = () => ({ startRow: 0, endRow: 29, startColumn: 0, endColumn: 15 })
}

/** Split at C5: the top pane shows rows 1..4, the left pane columns A..B */
function splitAtC5(split: SplitController, worksheet: FWorksheet) {
  worksheet.getRange('C5').activate()
  expect(split.toggle()).toBe(true)
}

async function insertRowAt(univerAPI: FUniver, row: number) {
  await univerAPI.executeCommand(InsertRowCommand.id, {
    unitId: UNIT_ID,
    subUnitId: SHEET_ID,
    direction: Direction.UP,
    range: { startRow: row, endRow: row, startColumn: 0, endColumn: 25, rangeType: RANGE_TYPE.ROW },
  })
}

async function removeRowAt(univerAPI: FUniver, row: number) {
  await univerAPI.executeCommand(RemoveRowCommand.id, {
    unitId: UNIT_ID,
    subUnitId: SHEET_ID,
    range: { startRow: row, endRow: row, startColumn: 0, endColumn: 25, rangeType: RANGE_TYPE.ROW },
  })
}

const SPLIT_C5: Freeze = { startRow: 4, startColumn: 2, ySplit: 4, xSplit: 2 }
const NO_FREEZE: Freeze = { startRow: -1, startColumn: -1, ySplit: 0, xSplit: 0 }

describe('a split through row edits and undo', () => {
  it('stays a split when a row is inserted before the split line', async () => {
    const { univerAPI, worksheet, freezeNow, journal, states, split } = boot()
    splitAtC5(split, worksheet)
    expect(freezeNow()).toEqual(SPLIT_C5)

    await insertRowAt(univerAPI, 1)

    // the split line moved down with its rows, and is still the split
    expect(freezeNow()).toEqual({ ...SPLIT_C5, startRow: 5, ySplit: 5 })
    expect(split.sheetId()).toBe(SHEET_ID)
    expect(split.split()).toEqual({ ...SPLIT_C5, startRow: 5, ySplit: 5 })
    expect(states).toEqual([true])
    // and nothing reaches the file as a freeze
    expect(journal).toEqual([])
  })

  it('stays a split when a row before the split line is removed', async () => {
    const { univerAPI, worksheet, freezeNow, journal, states, split } = boot()
    splitAtC5(split, worksheet)

    await removeRowAt(univerAPI, 1)

    expect(freezeNow()).toEqual({ ...SPLIT_C5, startRow: 3, ySplit: 3 })
    expect(split.sheetId()).toBe(SHEET_ID)
    expect(states).toEqual([true])
    expect(journal).toEqual([])
  })

  it('stays a split through undo and redo of the edit', async () => {
    const { univerAPI, worksheet, freezeNow, journal, states, split } = boot()
    splitAtC5(split, worksheet)
    await insertRowAt(univerAPI, 1)
    await removeRowAt(univerAPI, 0)

    await univerAPI.undo()
    expect(freezeNow()).toEqual({ ...SPLIT_C5, startRow: 5, ySplit: 5 })
    await univerAPI.undo()
    expect(freezeNow()).toEqual(SPLIT_C5)
    expect(split.split()).toEqual(SPLIT_C5)
    await univerAPI.redo()
    expect(freezeNow()).toEqual({ ...SPLIT_C5, startRow: 5, ySplit: 5 })

    expect(split.sheetId()).toBe(SHEET_ID)
    expect(states).toEqual([true])
    expect(journal).toEqual([])
  })

  it('puts the sheet freeze back when an undo replays a split that has ended', async () => {
    const { univerAPI, worksheet, freezeNow, journal, states, split } = boot()
    splitAtC5(split, worksheet)
    await insertRowAt(univerAPI, 1)
    expect(split.toggle()).toBe(false)
    expect(freezeNow()).toEqual(NO_FREEZE)

    // the undo step holds the split's line from before the insert
    await univerAPI.undo()

    expect(freezeNow()).toEqual(NO_FREEZE)
    expect(split.sheetId()).toBeNull()
    expect(states).toEqual([true, false])
    expect(journal).toEqual([])
  })

  it('turns a split into a real freeze on Freeze Panes, which saves and undoes as one', async () => {
    const { univerAPI, worksheet, freezeNow, journal, states, split } = boot()
    splitAtC5(split, worksheet)

    worksheet.setFreeze({ startRow: 2, startColumn: -1, ySplit: 2, xSplit: 0 })

    expect(freezeNow()).toEqual({ startRow: 2, startColumn: -1, ySplit: 2, xSplit: 0 })
    expect(split.sheetId()).toBeNull()
    expect(states).toEqual([true, false])
    expect(journal).toEqual([{ frozenRows: 2, frozenColumns: 0 }])

    // undo puts back the sheet's own freeze from before the split, not the split
    await univerAPI.undo()
    expect(freezeNow()).toEqual(NO_FREEZE)
    expect(journal.at(-1)).toEqual({ frozenRows: 0, frozenColumns: 0 })
    expect(journal.some((freeze) => freeze.frozenRows === 4)).toBe(false)
    expect(split.sheetId()).toBeNull()

    await univerAPI.redo()
    expect(freezeNow()).toEqual({ startRow: 2, startColumn: -1, ySplit: 2, xSplit: 0 })
    expect(journal.at(-1)).toEqual({ frozenRows: 2, frozenColumns: 0 })
  })

  it('gives way to an undo of the sheet freeze while split', async () => {
    const { univerAPI, worksheet, freezeNow, journal, states, split } = boot()
    worksheet.setFreeze({ startRow: 1, startColumn: -1, ySplit: 1, xSplit: 0 })
    splitAtC5(split, worksheet)

    // the undo is the sheet's freeze going away: it is saved, and the split is gone
    await univerAPI.undo()

    expect(freezeNow()).toEqual(NO_FREEZE)
    expect(split.sheetId()).toBeNull()
    expect(states).toEqual([true, false])
    expect(journal).toEqual([
      { frozenRows: 1, frozenColumns: 0 },
      { frozenRows: 0, frozenColumns: 0 },
    ])
  })

  it('restores the sheet freeze when the split is turned off', () => {
    const { worksheet, freezeNow, journal, split } = boot()
    worksheet.setFreeze({ startRow: 1, startColumn: -1, ySplit: 1, xSplit: 0 })
    splitAtC5(split, worksheet)
    expect(split.toggle()).toBe(false)
    expect(freezeNow()).toEqual({ startRow: 1, startColumn: -1, ySplit: 1, xSplit: 0 })
    expect(journal).toEqual([{ frozenRows: 1, frozenColumns: 0 }])
  })
})
