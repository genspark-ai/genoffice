import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import {
  FUNCTION_NAMES_FINANCIAL,
  IFunctionService,
  UniverFormulaEnginePlugin,
} from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installAccrintFix } from '../src/renderer/accrint-function'
import type { UniverRuntime } from '../src/renderer/univer-state'

// Excel. The quarter from June to September has 92 days.
const oneQuarter = 'DATE(2021,6,1),DATE(2021,12,1),DATE(2021,9,1),0.05,1000,2'
const days: [formula: string, expected: number][] = [
  [`=ACCRINT(${oneQuarter},1)`, 12.568306010928962],
  [`=ACCRINT(${oneQuarter},2)`, 12.777777777777777],
  [`=ACCRINT(${oneQuarter},3)`, 12.602739726027398],
  // the first interest comes 18 years after the settlement
  ['=ACCRINT(DATE(1990,3,4),DATE(2010,7,5),DATE(1992,3,4),0.07,10000,4,1)', 1358.376068376],
  // the settlement is after the first interest date
  ['=ACCRINT(DATE(2021,6,1),DATE(2021,12,1),DATE(2022,3,1),0.025,5000,2,1)', 93.23770491803279],
  ['=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2021,1,1),0.025,5000,2,1)', 125.68681318681318],
  ['=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2021,1,1),0.025,5000,2,2)', 126.38888888888889],
  ['=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2021,4,1),0.075,100,2,1)', 9.354395604395604],
  // the settlement is periods before the first interest date
  ['=ACCRINT(DATE(2020,1,1),DATE(2021,7,1),DATE(2020,3,1),0.06,1000,2,1)', 9.281767955801],
  ['=ACCRINT(DATE(2020,1,1),DATE(2021,7,1),DATE(2020,9,15),0.06,1000,2,1)', 42.099447513812],
  ['=ACCRINT(DATE(2020,1,1),DATE(2021,7,1),DATE(2020,9,15),0.06,1000,4,0)', 42.333333333333],
  // FALSE with a settlement after the first interest date still counts from the issue
  ['=ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2021,4,1),0.06,1000,2,1,FALSE)', 75.164835164835],
  ['=ACCRINT(DATE(2020,2,15),DATE(2020,7,1),DATE(2022,2,10),0.06,1000,4,1,FALSE)', 119.67032967033],
]

// A1 is TRUE and A2 is FALSE.
const threeQuarters = 'DATE(2020,12,1),DATE(2021,12,1),DATE(2021,9,1),0.05,1000,2'
const lastArgument: [formula: string, expected: number][] = [
  [`=ACCRINT(${threeQuarters},0,A1)`, 37.5],
  [`=ACCRINT(${threeQuarters},1,A1)`, 37.568306010928964],
  [`=ACCRINT(${threeQuarters},1,A2)`, 12.568306010928962],
  [`=ACCRINT(${threeQuarters},1,FALSE)`, 12.568306010928962],
  [`=ACCRINT(${threeQuarters},1,2)`, 37.568306010928964],
]

const unchanged: [formula: string, expected: number | string][] = [
  // Excel's documented examples
  ['=ACCRINT(DATE(2008,3,1),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0)', 16.6666666667],
  ['=ACCRINT(DATE(2008,3,5),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0,FALSE)', 15.5555555556],
  ['=ACCRINT(DATE(2008,4,5),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0,TRUE)', 7.2222222222],
  [`=ACCRINT(${oneQuarter})`, 12.5],
  [`=ACCRINT(${oneQuarter},4)`, 12.5],
  ['=ACCRINT("2021-06-01","2021-12-01","2021-09-01",0.05,1000,2)', 12.5],
  ['=ACCRINT(DATE(2021,9,1),DATE(2021,12,1),DATE(2021,9,1),0.05,1000,2)', '#NUM!'],
  ['=ACCRINT(DATE(2021,6,1),DATE(2021,12,1),DATE(2021,9,1),0.05,1000,3)', '#NUM!'],
  [`=ACCRINT(${oneQuarter},5)`, '#NUM!'],
  [`=ACCRINT(${oneQuarter},1,"no")`, '#VALUE!'],
  ['=ACCRINT(DATE(2021,6,1),"soon",DATE(2021,9,1),0.05,1000,2)', '#VALUE!'],
  ['=ACCRINT(NA(),DATE(2021,12,1),DATE(2021,9,1),0.05,1000,2)', '#N/A'],
]

const all = [
  ...days,
  ...lastArgument,
  ...unchanged,
  // Excel, because the first period starts in 1899
  ['=ACCRINT(10,40,50,0.1,1000,2)', '#NUM!'] as const,
]

describe('ACCRINT', () => {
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
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 60, columnCount: 5, cellData: {} } },
    })
    installed = installAccrintFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('A1').setValue(true)
    sheet.getRange('A2').setValue(false)
    all.forEach(([formula], row) => sheet.getRange(row, 1).setFormula(formula))
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => univer.dispose())

  it.each(all.map(([formula, expected], row) => [formula, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      const value = api.getActiveWorkbook()!.getActiveSheet().getRange(row, 1).getValue()
      if (typeof expected === 'number') expect(value).toBeCloseTo(expected, 8)
      else expect(value).toBe(expected)
    },
  )

  it('puts the builtin back on dispose', () => {
    const service = univer.__getInjector().get(IFunctionService)
    const patched = service.getExecutor(FUNCTION_NAMES_FINANCIAL.ACCRINT)
    installed.dispose()
    expect(service.getExecutor(FUNCTION_NAMES_FINANCIAL.ACCRINT)).not.toBe(patched)
  })
})
