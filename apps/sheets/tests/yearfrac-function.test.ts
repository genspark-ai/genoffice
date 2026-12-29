import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import {
  FUNCTION_NAMES_DATE,
  IFunctionService,
  UniverFormulaEnginePlugin,
} from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import type { UniverRuntime } from '../src/renderer/univer-state'
import { installYearfracFix } from '../src/renderer/yearfrac-function'

// Days counted on a calendar, over the length of the one year they lie in.
const withinOneYear: [formula: string, expected: number][] = [
  ['=YEARFRAC(A1,A2,A3)', 365 / 365], // 2023-01-01 to 2024-01-01
  ['=YEARFRAC(DATE(2024,1,1),DATE(2025,1,1),1)', 366 / 366],
  ['=YEARFRAC(DATE(2023,3,15),DATE(2024,3,15),1)', 366 / 366],
  ['=YEARFRAC(DATE(2023,7,1),DATE(2024,3,1),1)', 244 / 366],
  ['=YEARFRAC(DATE(2023,7,1),DATE(2024,2,29),1)', 243 / 366],
  ['=YEARFRAC(DATE(2023,7,1),DATE(2024,2,28),1)', 242 / 365],
  ['=YEARFRAC(DATE(2024,2,29),DATE(2025,2,28),1)', 365 / 366],
  ['=YEARFRAC(DATE(2024,3,1),DATE(2025,3,1),1)', 365 / 365],
  ['=YEARFRAC(DATE(2024,7,1),DATE(2025,3,1),1)', 243 / 365],
  ['=YEARFRAC(DATE(2024,1,1),DATE(2023,1,1),1)', 365 / 365],
  ['=YEARFRAC(DATE(2023,1,1)+0.75,DATE(2024,1,1)+0.25,1)', 365 / 365],
  ['=YEARFRAC("2023-01-01","2024-01-01",1)', 365 / 365],
  // whole years of service on the first anniversary
  ['=INT(YEARFRAC(A1,A2,1))', 1],
]

const unchanged: [formula: string, expected: unknown][] = [
  ['=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)', 211 / 366], // Excel's documented example
  ['=YEARFRAC(DATE(2023,1,1),DATE(2023,12,31),1)', 364 / 365],
  // one day over a year, and two years: the average of all years touched
  ['=YEARFRAC(DATE(2023,1,1),DATE(2024,1,2),1)', 366 / ((365 + 366) / 2)],
  ['=YEARFRAC(DATE(2023,1,1),DATE(2025,1,1),1)', 731 / ((365 + 366 + 365) / 3)],
  ['=YEARFRAC(A1,A1,1)', 0],
  ['=YEARFRAC(A1,A2)', 360 / 360],
  ['=YEARFRAC(DATE(2023,7,1),DATE(2024,3,1),0)', 240 / 360],
  ['=YEARFRAC(DATE(2023,7,1),DATE(2024,3,1),2)', 244 / 360],
  ['=YEARFRAC(DATE(2023,7,1),DATE(2024,3,1),3)', 244 / 365],
  ['=YEARFRAC(DATE(2023,7,1),DATE(2024,3,1),4)', 240 / 360],
  ['=YEARFRAC(A1,A2,5)', '#NUM!'],
  ['=YEARFRAC("soon",A2,1)', '#VALUE!'],
  ['=YEARFRAC(A1,NA(),1)', '#N/A'],
]

const all = [...withinOneYear, ...unchanged]

describe('YEARFRAC actual/actual', () => {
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
    installed = installYearfracFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('A1').setValue(44927) // 2023-01-01
    sheet.getRange('A2').setValue(45292) // 2024-01-01
    sheet.getRange('A3').setValue(1)
    all.forEach(([formula], row) => sheet.getRange(row, 5).setFormula(formula))
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => univer.dispose())

  it.each(all.map(([formula, expected], row) => [formula, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      const value = api.getActiveWorkbook()!.getActiveSheet().getRange(row, 5).getValue()
      if (typeof expected === 'number') expect(value).toBeCloseTo(expected, 9)
      else expect(value).toBe(expected)
    },
  )

  it('puts the builtin back on dispose', () => {
    const service = univer.__getInjector().get(IFunctionService)
    const patched = service.getExecutor(FUNCTION_NAMES_DATE.YEARFRAC)
    installed.dispose()
    expect(service.getExecutor(FUNCTION_NAMES_DATE.YEARFRAC)).not.toBe(patched)
  })
})
