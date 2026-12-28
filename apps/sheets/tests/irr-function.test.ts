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

import { installIrrFix, solveReturn } from '../src/renderer/irr-function'
import type { UniverRuntime } from '../src/renderer/univer-state'

// The rates can be checked by hand. 1,400 less 25% is 1,050, and 600 after the
// first 450. Less 25% that is 450, the second payment.
const losses: [formula: string, expected: number][] = [
  ['=IRR(A1:A3)', -0.25],
  ['=IRR(A1:A3,B4)', -0.25], // a guess from a cell
  ['=IRR({-922.5;128;128;128;128})', -0.2],
  ['=IRR({-200;0;10;-10;300},0.5)', 0.1077814124169], // Excel
  ['=XIRR({-600;100;100},B1:B3)', -0.5],
]

const negativeGuesses: [formula: string, expected: number][] = [
  ['=XIRR(A1:A3,B1:B3,-0.2)', -0.25],
  ['=XIRR({105091006;-103250941.8647},{36626;36646},-0.1)', -0.2755730099976], // Excel
]

const unchanged: [formula: string, expected: unknown][] = [
  // Excel's documented examples
  ['=IRR({-70000;12000;15000;18000;21000})', -0.0212448482734],
  ['=IRR({-70000;12000;15000;18000;21000;26000})', 0.0866309480365],
  ['=IRR({-70000;12000;15000},-0.1)', -0.4435069413346],
  ['=XIRR({-10000;2750;4250;3250;2750},{39448;39508;39751;39859;39904},0.1)', 0.373362535],
  ['=IRR({100;200})', '#NUM!'], // nothing was paid
  ['=IRR({-100;300;-300})', '#NUM!'], // no rate fits
  ['=IRR(A1:A3,NA())', '#N/A'],
  ['=IRR(A1:A3,SQRT(-1))', '#NUM!'],
  ['=XIRR({-100;110},{44197;44562},-1)', '#NUM!'],
  ['=XIRR({-100;110},{44197;44562;44927},-0.1)', '#NUM!'],
  ['=XIRR(A1:A3,B1:B3,SQRT(-1))', '#NUM!'],
  ['=XIRR(A1:A3,"soon")', '#VALUE!'],
]

const all = [...losses, ...negativeGuesses, ...unchanged]

describe('IRR and XIRR', () => {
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
    installed = installIrrFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    const cells = [
      [-1400, 44197], // 2021-01-01
      [450, 44562], // 2022-01-01
      [450, 44927], // 2023-01-01
    ]
    cells.forEach(([amount, date], row) => {
      sheet.getRange(row, 0).setValue(amount!)
      sheet.getRange(row, 1).setValue(date!)
    })
    sheet.getRange('B4').setValue(0.1)
    all.forEach(([formula], row) => sheet.getRange(row, 5).setFormula(formula))
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => univer.dispose())

  it.each(all.map(([formula, expected], row) => [formula, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      const value = api.getActiveWorkbook()!.getActiveSheet().getRange(row, 5).getValue()
      if (typeof expected === 'number') expect(value).toBeCloseTo(expected, 7)
      else expect(value).toBe(expected)
    },
  )

  it('takes the rate that is closest to the guess', () => {
    // 100, then 250 back, then 150 more to pay is right at 0% and at 50%.
    const presentValue = (rate: number): number => -100 + 250 / (1 + rate) - 150 / (1 + rate) ** 2
    expect(solveReturn(presentValue, 0.1)).toBeCloseTo(0, 9)
    expect(solveReturn(presentValue, 0.6)).toBeCloseTo(0.5, 9)
  })

  it('puts the builtins back on dispose', () => {
    const service = univer.__getInjector().get(IFunctionService)
    const names = [FUNCTION_NAMES_FINANCIAL.IRR, FUNCTION_NAMES_FINANCIAL.XIRR]
    const patched = names.map((name) => service.getExecutor(name))
    installed.dispose()
    names.forEach((name, at) => expect(service.getExecutor(name)).not.toBe(patched[at]))
  })
})
