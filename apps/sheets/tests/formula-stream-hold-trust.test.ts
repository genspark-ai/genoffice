/**
 * A formula-mode workbook trusts the values its file cached, as Excel does:
 * its own cells streaming in start no calculation, and once it is complete
 * only the formula cells that arrived without a value are calculated. The
 * user's edits recalculate as always, during the load and after it.
 */
import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  Univer,
  UniverInstanceType,
} from '@univerjs/core'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { describe, expect, it } from 'vitest'

import {
  FORMULA_STREAM_HOLD_MS,
  installFormulaStreamHold,
  noteFormulaStreamChunk,
  requestRecalcAfterStream,
} from '../src/renderer/formula-stream-hold'
import { journalSuppression } from '../src/renderer/univer-state'

const START_MUTATION = 'formula.mutation.set-formula-calculation-start'

function setup() {
  const univer = new Univer({ logLevel: LogLevel.ERROR, locale: LocaleType.EN_US, locales: {} })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  const injector = univer.__getInjector()
  const loading = { on: true }
  installFormulaStreamHold({ univer, univerAPI: null as never } as never, () => loading.on)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb1',
    sheetOrder: ['s1'],
    name: 'wb',
    styles: {},
    sheets: { s1: { id: 's1', name: 'S', rowCount: 10, columnCount: 5, cellData: {} } },
  })
  const commandService = injector.get(ICommandService)
  const starts: { forced: boolean }[] = []
  commandService.onCommandExecuted((command) => {
    if (command.id !== START_MUTATION) return
    starts.push({
      forced: (command.params as { forceCalculation?: boolean }).forceCalculation === true,
    })
  })
  const write = (value: Record<number, Record<number, unknown>>) =>
    commandService.executeCommand('sheet.command.set-range-values', {
      unitId: 'wb1',
      subUnitId: 's1',
      range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 3 },
      value,
    })
  const fileWrite = async (value: Record<number, Record<number, unknown>>) => {
    journalSuppression.active = true
    try {
      await write(value)
    } finally {
      journalSuppression.active = false
    }
    noteFormulaStreamChunk()
  }
  const sheet = (
    injector.get(IUniverInstanceService).getUnit('wb1') as unknown as {
      getSheetBySheetId(id: string): { getCellRaw(row: number, column: number): { v?: unknown } }
    }
  ).getSheetBySheetId('s1')
  const value = (column: number) => sheet.getCellRaw(0, column)?.v
  const settle = () => new Promise((resolve) => setTimeout(resolve, FORMULA_STREAM_HOLD_MS + 900))
  return { univer, loading, starts, write, fileWrite, value, settle }
}

describe('a formula-mode load trusts cached values', () => {
  it('calculates only the formula cells the file left without a value', async () => {
    const t = setup()
    // B1's cached 999 is not what =A1*2 gives: the file's value stands
    await t.fileWrite({ 0: { 0: { v: 5 }, 1: { f: '=A1*2', v: 999 }, 2: { f: '=A1+1' } } })
    await t.settle()
    expect(t.value(1)).toBe(999)
    expect(t.value(2)).toBeUndefined()

    t.loading.on = false
    requestRecalcAfterStream(false)
    await t.settle()
    expect(t.starts.at(-1)?.forced).toBe(false)
    expect(t.value(2)).toBe(6)
    expect(t.value(1)).toBe(999)

    // the user's edit recalculates its dependents as always
    await t.write({ 0: { 0: { v: 7 } } })
    await t.settle()
    expect(t.value(1)).toBe(14)
    expect(t.value(2)).toBe(8)
    t.univer.dispose()
  }, 20_000)

  it('an edit while the file loads still recalculates', async () => {
    const t = setup()
    await t.fileWrite({ 0: { 0: { v: 5 }, 1: { f: '=A1*2', v: 10 } } })
    await t.write({ 0: { 3: { v: 1 }, 0: { v: 6 } } })
    await t.settle()
    expect(t.value(1)).toBe(12)
    t.univer.dispose()
  }, 20_000)

  it('a file that asks for it recalculates everything', async () => {
    const t = setup()
    await t.fileWrite({ 0: { 0: { v: 5 }, 1: { f: '=A1*2', v: 999 } } })
    await t.settle()
    expect(t.value(1)).toBe(999)
    t.loading.on = false
    requestRecalcAfterStream(true)
    await t.settle()
    expect(t.starts.at(-1)?.forced).toBe(true)
    expect(t.value(1)).toBe(10)
    t.univer.dispose()
  }, 20_000)
})
