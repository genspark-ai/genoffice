import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import '@univerjs/engine-formula/facade'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { installDefinedNameCacheFix } from '../src/renderer/defined-name-cache'
import type { UniverRuntime } from '../src/renderer/univer-state'

/** Costs stands for $B$2:$B$9 and Limit for $B$8. */
const WITH_NAMES = ['=SUM(Costs)', '=B3/SUM(Costs)', '=COUNTIF(Costs,">5")', '=Limit*2']
const WITH_CELLS = ['=SUM($B$2:$B$9)', '=B3/SUM($B$2:$B$9)', '=COUNTIF($B$2:$B$9,">5")', '=$B$8*2']

describe('formulas with names', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }
  const sheet = () => api.getActiveWorkbook()!.getActiveSheet()
  // They are in D1:G1 and H1:K1, above the rows that change.
  const results = () => {
    const values = [3, 4, 5, 6, 7, 8, 9, 10].map((i) => sheet().getSheet().getCellRaw(0, i)?.v)
    return { withNames: values.slice(0, 4), withCells: values.slice(4) }
  }

  beforeEach(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    const values = [2, 3, 4, 5, 6, 7, 8, 9].map((v) => [v - 1, { 1: { v } }])
    const formulas = [...WITH_NAMES, ...WITH_CELLS].map((f, i) => [3 + i, { f }])
    const cellData = { ...Object.fromEntries(values), 0: Object.fromEntries(formulas) }
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Data', cellData } },
    })
    installed = installDefinedNameCacheFix({ univer } as unknown as UniverRuntime)
    api = FUniver.newAPI(univer)
    api.getActiveWorkbook()!.insertDefinedName('Costs', 'Data!$B$2:$B$9')
    api.getActiveWorkbook()!.insertDefinedName('Limit', 'Data!$B$8')
    await vi.waitFor(() => expect(results().withNames).toEqual([44, 3 / 44, 4, 16]), 10_000)
  }, 20_000)

  afterEach(() => {
    installed.dispose()
    univer.dispose()
  })

  it('use the cells that the names have after a row was inserted', async () => {
    sheet().insertRowsBefore(4, 1)
    sheet().getRange('B5').setValue(100)
    sheet().getRange('B9').setValue(80)
    await vi.waitFor(() => expect(results().withCells).toEqual([216, 3 / 216, 5, 160]), 10_000)
    expect(results().withNames).toEqual(results().withCells)
  }, 20_000)

  it('use the cells that a name gets in the Name Manager', async () => {
    const names = api.getActiveWorkbook()!.getDefinedNames()
    names.find((name) => name.getName() === 'Costs')!.setRef('Data!$B$2:$B$4')
    await vi.waitFor(() => expect(results().withNames).toEqual([9, 3 / 9, 0, 16]), 10_000)
  }, 20_000)

  it('use the names of the workbook that is opened next', async () => {
    api.disposeUnit('wb')
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb2',
      sheetOrder: ['s1'],
      sheets: {
        s1: { id: 's1', name: 'Data', cellData: { 1: { 1: { v: 7 } }, 2: { 1: { v: 8 } } } },
      },
    })
    api.getActiveWorkbook()!.insertDefinedName('Costs', 'Data!$B$2')
    // Until the engine is done with the new name, it parses formulas with it again.
    await new Promise((resolve) => setTimeout(resolve, 300))
    WITH_NAMES.forEach((f, i) =>
      sheet()
        .getRange(0, 3 + i)
        .setValue({ f }),
    )
    await vi.waitFor(() => expect(results().withNames).toEqual([7, 8 / 7, 1, '#NAME?']), 10_000)
  }, 20_000)
})
