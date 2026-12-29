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

import { installOddPeriodFix } from '../src/renderer/odd-period-functions'
import type { UniverRuntime } from '../src/renderer/univer-state'

// Excel. Several coupon periods pass before the first coupon.
const firstPeriod: [formula: string, expected: number][] = [
  ['=ODDFPRICE(A1,A2,A3,A4,0.07,0.1,100,4,0)', 80.27643034904],
  ['=ODDFPRICE(A1,A2,A3,A4,0.07,0.1,100,4,3)', 80.2159779443],
  ['=ODDFPRICE(A1,A2,A3,A4,0.1,0.1,130,4,1)', 109.8869960869],
  ['=ODDFPRICE(A1,A2,A3,A4,0.07,0.1,130,4,2)', 91.27685855263],
  ['=ODDFPRICE(A1,A2,A3,A4,0.07,0.03,130,4,4)', 156.4134424812],
  // The price above belongs to a yield of 10%.
  ['=ODDFYIELD(A1,A2,A3,A4,0.07,80.2159779443,100,4,3)', 0.1],
  // The coupons are at the end of a month and the settlement is on 14 May.
  [
    '=ODDFPRICE(DATE(2001,5,14),DATE(2004,3,31),DATE(2001,3,31),DATE(2003,3,31),0.1,0.03,67,2,2)',
    87.16622280219,
  ],
  // Accrued interest since 1977.
  [
    '=ODDFPRICE(DATE(1993,11,30),DATE(2003,5,14),DATE(1977,5,4),DATE(2002,5,14),0.1,0.1,130,2,4)',
    -0.3093429885595,
  ],
]

// Excel
const lastPeriod: [formula: string, expected: number][] = [
  [
    '=ODDLPRICE(DATE(1999,2,28),DATE(2008,2,29),DATE(1992,11,30),0.07,0.03,130,4,0)',
    142.8797160931,
  ],
  ['=ODDLPRICE(DATE(1999,2,28),DATE(2000,2,28),DATE(1998,2,28),0.1,0.1,67,2,1)', 69.09090909091],
  ['=ODDLPRICE(DATE(1999,2,28),DATE(2010,6,5),DATE(1998,2,28),0.07,0.03,100,1,2)', 131.9118682939],
  ['=ODDLPRICE(DATE(2001,5,14),DATE(2010,6,30),DATE(2001,3,31),0.1,0.03,67,2,3)', 124.0045188372],
  ['=ODDLYIELD(DATE(1999,2,28),DATE(2008,2,29),DATE(1998,2,28),0.1,130,130,2,1)', 0.07145013802623],
  ['=ODDLYIELD(DATE(1998,2,28),DATE(2008,2,29),DATE(1997,2,28),0.1,67,67,2,4)', 0.1299062049062],
  ['=ODDLYIELD(DATE(2008,6,30),DATE(2010,6,30),DATE(1998,2,28),0.1,100,130,1,2)', 0.1230014469446],
]

const shortFirst = 'DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1)'
const shortLast = 'DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15)'
const unchanged: [formula: string, expected: number | string][] = [
  // Excel's documented examples
  [`=ODDFPRICE(${shortFirst},0.0785,0.0625,100,2,1)`, 113.5977174740789],
  [`=ODDFYIELD(${shortFirst},0.0575,84.5,100,2,0)`, 0.0772455415973],
  [`=ODDLPRICE(${shortLast},0.0375,0.0405,100,2,0)`, 99.87828601472134],
  [
    '=ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)',
    0.04519223562916898,
  ],
  [`=ODDLPRICE(${shortLast},0.0375,0.0405,100,2)`, 99.87828601472134],
  [`=ODDLYIELD(${shortLast},0.0375,99.87828601472134,100,2)`, 0.0405],
  ['=ODDLPRICE("2008-02-07","2008-06-15","2007-10-15",0.0375,0.0405,100,2)', 99.87828601472134],
  [`=ODDFPRICE(${shortFirst},0.0785,-0.0625,100,2)`, '#NUM!'],
  [`=ODDFYIELD(${shortFirst},0.0575,0,100,2)`, '#NUM!'],
  [`=ODDFYIELD(${shortFirst},0.0575,84.5,100,3)`, '#NUM!'],
  [`=ODDLYIELD(${shortLast},0.0375,99.875,0,2)`, '#NUM!'],
  // The first coupon has to be a whole number of coupon periods before the maturity.
  [
    '=ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,4,1),0.08,0.06,100,2)',
    '#NUM!',
  ],
  ['=ODDLPRICE(DATE(2008,2,7),"soon",DATE(2007,10,15),0.0375,0.0405,100,2)', '#VALUE!'],
  [`=ODDFYIELD(${shortFirst},NA(),84.5,100,2)`, '#N/A'],
]

const all = [...firstPeriod, ...lastPeriod, ...unchanged]

describe('bonds with an odd first or last period', () => {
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
    installed = installOddPeriodFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    // settlement, maturity, issue and first coupon
    const dates = ['1998,2,28', '2008,2,29', '1997,2,28', '1999,2,28']
    dates.forEach((date, row) => sheet.getRange(row, 0).setFormula(`=DATE(${date})`))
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

  it('puts the builtins back on dispose', () => {
    const service = univer.__getInjector().get(IFunctionService)
    const patched = service.getExecutor(FUNCTION_NAMES_FINANCIAL.ODDFPRICE)
    installed.dispose()
    expect(service.getExecutor(FUNCTION_NAMES_FINANCIAL.ODDFPRICE)).not.toBe(patched)
  })
})
