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

import { installCouponFix } from '../src/renderer/coupon-functions'
import type { UniverRuntime } from '../src/renderer/univer-state'

const asText = (formula: string): string => `=TEXT(${formula},"yyyy-mm-dd")`

// The bond pays on the day it matures, or on the last day of a shorter month.
const dates: [formula: string, expected: string][] = [
  [asText('COUPPCD(DATE(2026,12,29),DATE(2030,8,30),2)'), '2026-08-30'],
  [asText('COUPNCD(DATE(2026,12,29),DATE(2030,8,30),2)'), '2027-02-28'],
  [asText('COUPNCD(DATE(2027,12,29),DATE(2030,8,30),2)'), '2028-02-29'],
  [asText('COUPNCD(DATE(2023,5,29),DATE(2040,1,30),4)'), '2023-07-30'],
  [asText('COUPPCD(DATE(2026,12,29),DATE(2032,2,29),1)'), '2026-02-28'],
  [asText('COUPNCD(DATE(2026,12,29),DATE(2032,2,29),1)'), '2027-02-28'],
  [asText('COUPNCD(DATE(2027,12,29),DATE(2032,2,29),1)'), '2028-02-29'],
  [asText('COUPPCD(DATE(2028,3,15),DATE(2030,2,28),1)'), '2028-02-29'], // always the last day
  [asText('COUPNCD(DATE(2028,3,15),DATE(2030,2,28),2)'), '2028-08-31'],
  [asText('COUPPCD(DATE(2026,12,29),DATE(2028,2,28),2)'), '2026-08-28'], // not in a leap year
  [asText('COUPPCD("2026-12-29","2030-08-30",2)'), '2026-08-30'],
]

const counts: [formula: string, expected: number][] = [
  ['=COUPNUM(DATE(2043,7,30),DATE(2052,10,30),4)', 37],
  ['=COUPDAYS(DATE(2026,12,29),DATE(2030,8,30),2,1)', 181],
  ['=COUPDAYBS(DATE(2026,12,29),DATE(2030,8,30),2,1)', 121],
  ['=COUPDAYSNC(DATE(2026,12,29),DATE(2030,8,30),2,1)', 61],
  // Excel
  ['=COUPNCD(DATE(2003,2,14),DATE(2008,2,29),1,1)', 37680],
  ['=COUPPCD(DATE(1980,3,15),DATE(2000,2,28),1,2)', 29279],
  ['=COUPDAYBS(DATE(1993,12,31),DATE(2000,2,28),1,0)', 301],
  ['=COUPDAYBS(DATE(1993,2,28),DATE(2000,2,28),2,0)', 0],
  ['=COUPDAYBS(DATE(2007,10,31),DATE(2008,2,29),2,4)', 60],
  ['=COUPDAYSNC(DATE(1980,2,15),DATE(1994,1,31),1,0)', 345],
  ['=COUPDAYSNC(DATE(1980,2,15),DATE(2000,2,28),1,0)', 13],
  ['=COUPDAYSNC(DATE(1993,2,28),DATE(1994,1,31),4,4)', 62],
  ['=COUPDAYSNC(DATE(1980,2,15),DATE(2008,2,29),1,1)', 14],
  // Excel, although the coupons are 184 and 183 days apart
  ['=COUPDAYS(DATE(2024,4,1),DATE(2026,8,31),2,1)', 182],
  ['=COUPDAYS(DATE(2024,1,15),DATE(2026,8,30),2,1)', 184],
]

const unchanged: [formula: string, expected: unknown][] = [
  // Excel's documented examples
  ['=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,1)', 71],
  ['=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,1)', 181],
  ['=COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,1)', 110],
  [asText('COUPNCD(DATE(2011,1,25),DATE(2011,11,15),2,1)'), '2011-05-15'],
  ['=COUPNUM(DATE(2007,1,25),DATE(2008,11,15),2,1)', 4],
  [asText('COUPPCD(DATE(2011,1,25),DATE(2011,11,15),2,1)'), '2010-11-15'],
  ['=COUPDAYS(DATE(2026,12,29),DATE(2030,8,30),2)', 180],
  ['=COUPDAYS(DATE(2026,12,29),DATE(2030,8,30),2,3)', 182.5],
  ['=COUPPCD(DATE(2026,8,30),DATE(2030,8,30),2)', 46264], // the coupon of the same day
  ['=COUPNCD(DATE(2026,12,29),DATE(2030,8,30),3)', '#NUM!'],
  ['=COUPNCD(DATE(2030,8,30),DATE(2030,8,30),2)', '#NUM!'],
  ['=COUPNCD(DATE(2026,12,29),"soon",2)', '#VALUE!'],
  ['=COUPNCD(NA(),DATE(2030,8,30),2)', '#N/A'],
  // several dates at once are refused, as before: no result is made from the first one
  ['=COUPNCD({46385,46386},DATE(2030,8,30),2)', '#VALUE!'],
  ['=COUPDAYS({46385,46386},DATE(2030,8,30),2,1)', '#VALUE!'],
]

const all = [...dates, ...counts, ...unchanged]

describe('coupon functions', () => {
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
    installed = installCouponFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    all.forEach(([formula], row) => sheet.getRange(row, 0).setFormula(formula))
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => univer.dispose())

  it.each(all.map(([formula, expected], row) => [formula, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      expect(api.getActiveWorkbook()!.getActiveSheet().getRange(row, 0).getValue()).toBe(expected)
    },
  )

  it('puts the builtins back on dispose', () => {
    const service = univer.__getInjector().get(IFunctionService)
    const patched = service.getExecutor(FUNCTION_NAMES_FINANCIAL.COUPNCD)
    installed.dispose()
    expect(service.getExecutor(FUNCTION_NAMES_FINANCIAL.COUPNCD)).not.toBe(patched)
  })
})
