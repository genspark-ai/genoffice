import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import {
  FUNCTION_NAMES_FINANCIAL,
  IFunctionService,
  NumberValueObject,
  UniverFormulaEnginePlugin,
} from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { createDbExecutor, installDbFix } from '../src/renderer/db-function'
import type { UniverRuntime } from '../src/renderer/univer-state'

// The example in Excel's help: something bought for 1,000,000 is worth 100,000
// after 6 years. The first year has 7 months and the last period the other 5.
const lastPeriods: [formula: string, expected: number][] = [
  ['=DB(A1,A2,A3,7,7)', 15845.1],
  ['=DB(A1,A2,A3,A4,A4)', 15845.1],
  ['=DB("1000000",A2,"6",7,"7")', 15845.1],
  ['=SUM(DB(A1,A2,A3,{1,2,3,4,5,6,7},7))', 896634.33],
  ['=SUM(DB(A1,A2,A3,B1:B7,7))', 896634.33],
  // 90% a year. 4 months are 30, a year of the other 70 is 63, and 8 months of it 42.
  ['=DB(100,10,1,2,4)', 42],
  ['=DB(A1,0,A3,7,7)', 0], // nothing was left to lose after the second period
]

const unchanged: [formula: string, expected: unknown][] = [
  ['=DB(A1,A2,A3,1,7)', 186083.33],
  ['=DB(A1,A2,A3,2,7)', 259639.42],
  ['=DB(A1,A2,A3,3,7)', 176814.44],
  ['=DB(A1,A2,A3,4,7)', 120410.64],
  ['=DB(A1,A2,A3,5,7)', 81999.64],
  ['=DB(A1,A2,A3,6,7)', 55841.76],
  // a whole first year has no other months
  ['=DB(A1,A2,A3,7)', '#NUM!'],
  ['=DB(A1,A2,A3,7,)', '#NUM!'],
  ['=DB(A1,A2,A3,7,12)', '#NUM!'],
  ['=DB(A1,A2,A3,8,7)', '#NUM!'],
  ['=DB(A1,A2,A3,0,7)', '#NUM!'],
  ['=DB(A1,A2,A3,7,0)', '#NUM!'],
  ['=DB(A1,A2,A3,7,13)', '#NUM!'],
  ['=DB(A1,A2,0,1,7)', '#NUM!'],
  ['=DB(A1,-1,A3,7,7)', '#NUM!'],
  ['=DB(A1,A2,A3,SQRT(-1),7)', '#NUM!'],
  ['=DB(SQRT(-1),A2,A3,7,7)', '#NUM!'],
  ['=DB(A1,A2,A3,"soon",7)', '#VALUE!'],
  ['=DB(A1,A2,A3,NA(),7)', '#N/A'],
]

const all = [...lastPeriods, ...unchanged]

describe('DB', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }

  beforeAll(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 60, columnCount: 10, cellData: {} } },
    })
    installed = installDbFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    const inputs = [1000000, 100000, 6, 7]
    inputs.forEach((input, row) => sheet.getRange(row, 0).setValue(input))
    for (let period = 1; period <= 7; period += 1) sheet.getRange(period - 1, 1).setValue(period)
    all.forEach(([formula], row) => sheet.getRange(row, 5).setFormula(formula))
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => univer.dispose())

  it.each(all.map(([formula, expected], row) => [formula, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      const value = api.getActiveWorkbook()!.getActiveSheet().getRange(row, 5).getValue()
      if (typeof expected === 'number') expect(value).toBeCloseTo(expected, 2)
      else expect(value).toBe(expected)
    },
  )

  it('shows the last period as an amount of money, like the others', () => {
    const db = createDbExecutor()!
    const formats = [6, 7].map((period) => {
      const args = [1000000, 100000, 6, period, 7].map((arg) => NumberValueObject.create(arg))
      return (db.calculate(...args) as NumberValueObject).getPattern()
    })
    expect(formats[0]).toContain('#,##0.00')
    expect(formats[1]).toBe(formats[0])
  })

  it('puts the builtin back on dispose', () => {
    const service = univer.__getInjector().get(IFunctionService)
    const patched = service.getExecutor(FUNCTION_NAMES_FINANCIAL.DB)
    installed.dispose()
    expect(service.getExecutor(FUNCTION_NAMES_FINANCIAL.DB)).not.toBe(patched)
  })
})
