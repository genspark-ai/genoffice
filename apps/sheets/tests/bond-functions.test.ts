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

import { installBondFix } from '../src/renderer/bond-functions'
import type { UniverRuntime } from '../src/renderer/univer-state'

// Excel. The coupons are on the last day of the month.
const monthEnds: [formula: string, expected: number][] = [
  ['=PRICE(DATE(1993,2,28),DATE(2008,2,29),0.1,0.03,67,1,2)', 162.3841013433],
  ['=PRICE(DATE(1993,2,28),DATE(2008,2,29),0.07,0.03,130,2,4)', 167.2245489097],
  ['=PRICE(DATE(1980,3,15),DATE(2000,2,28),0.1,0.03,130,1,3)', 220.6004612672],
  ['=PRICE(DATE(2003,2,14),DATE(2008,2,29),0.07,0.1,67,4,0)', 68.17403988696],
  ['=PRICE(DATE(1980,3,15),DATE(2000,2,28),0.07,0.03,100,4,1)', 159.8960001557],
  ['=YIELD(DATE(1993,2,28),DATE(2008,2,29),0.1,162.3841013433,67,1,2)', 0.03],
  ['=DURATION(DATE(1993,2,28),DATE(2008,2,29),200,0.1,1,2)', 6.280305675463],
  ['=DURATION(DATE(1980,3,15),DATE(2000,2,28),100,0.1,2,0)', 7.14363403449],
  ['=MDURATION(DATE(1993,2,28),DATE(2008,2,29),100,0.03,1,2)', 7.236990557706],
  ['=MDURATION(DATE(2007,10,31),DATE(2008,2,29),200,0.1,4,4)', 0.2029538632795],
]

// Excel. The price comes from PRICE with this yield.
const lastPeriod: [formula: string, expected: number][] = [
  ['=YIELD(DATE(1993,12,31),DATE(1994,1,31),0.07,99.73831893118,100,1,2)', 0.1],
  ['=YIELD(DATE(1980,2,15),DATE(1980,5,4),0.07,100.772463578,100,1,2)', 0.03],
  ['=YIELD(DATE(1980,2,15),DATE(1980,5,4),0.07,100.852753401,100,2,3)', 0.03],
]

const otherYields: [formula: string, expected: number][] = [
  // the price is higher than all payments together
  ['=YIELD(DATE(2026,1,1),DATE(2036,1,1),0,110,100,1)', (100 / 110) ** 0.1 - 1],
  // the price is far away from the face value
  ['=YIELD(A1,A2,0.4,PRICE(A1,A2,0.4,0.03,100,2),100,2)', 0.03],
]

const unchanged: [formula: string, expected: number | string][] = [
  // Excel's documented examples
  ['=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)', 94.6343616213],
  ['=YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)', 0.0650000068],
  ['=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)', 10.919145281591925],
  ['=MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)', 5.7356698139],
  ['=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2)', 94.6343616213],
  ['=PRICE("2008-02-15","2017-11-15",0.0575,0.065,100,2)', 94.6343616213],
  ['=PRICE(DATE(2017,11,15),DATE(2008,2,15),0.0575,0.065,100,2)', '#NUM!'],
  ['=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,-0.065,100,2)', '#NUM!'],
  ['=YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,0,100,2)', '#NUM!'],
  ['=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,3)', '#NUM!'],
  ['=MDURATION(DATE(2008,1,1),"soon",0.08,0.09,2)', '#VALUE!'],
  ['=PRICE(NA(),DATE(2017,11,15),0.0575,0.065,100,2)', '#N/A'],
]

const all = [...monthEnds, ...lastPeriod, ...otherYields, ...unchanged]

describe('bond functions', () => {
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
    installed = installBondFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('A1').setFormula('=DATE(2026,9,1)')
    sheet.getRange('A2').setFormula('=DATE(2119,5,4)')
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
    const patched = service.getExecutor(FUNCTION_NAMES_FINANCIAL.PRICE)
    installed.dispose()
    expect(service.getExecutor(FUNCTION_NAMES_FINANCIAL.PRICE)).not.toBe(patched)
  })
})
