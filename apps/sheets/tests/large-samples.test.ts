import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installLargeSamples } from '../src/renderer/large-samples'
import type { UniverRuntime } from '../src/renderer/univer-state'

/// B1:B3 is 580, 600 and 620. The probabilities are sums with 40 digits.
const formulas: [formula: string, expected: number | string][] = [
  ['=BINOM.DIST(600,12000,0.05,TRUE)', 0.510859092198493],
  ['=BINOM.DIST(600,12000,0.05,FALSE)', 0.016707526574753],
  ['=BINOM.DIST(300,2000,0.1,FALSE)', 5.89156618439235e-13],
  ['=BINOM.DIST(0,2000,0.001,FALSE)', 0.1351999253975],
  ['=BINOM.DIST(2000,2000,0.999,FALSE)', 0.1351999253975],
  ['=BINOM.DIST(3,2000,0.001,TRUE)', 0.857213766793324],
  ['=BINOM.DIST(2000,2000,1,TRUE)', 1],
  ['=BINOM.DIST(7,2000,0,TRUE)', 1],
  ['=BINOMDIST(5000,10000,0.5,TRUE)', 0.503989323069691],
  ['=BINOM.DIST.RANGE(12000,0.05,580,620)', 0.60948087795665],
  ['=BINOM.DIST.RANGE(12000,0.05,700,12000)', 2.33472194844559e-5],
  ['=BINOM.DIST.RANGE(12000,0.05,600)', 0.016707526574753],
  ['=BINOM.INV(10000,0.5,0.95)', 5082],
  ['=BINOM.INV(12000,0.05,0.025)', 554],
  ['=CRITBINOM(12000,0.05,0.975)', 647],
  // 500 or less of 1,001 is exactly a half
  ['=BINOM.INV(1001,0.5,0.5)', 500],
  ['=POISSON.DIST(200,200,FALSE)', 0.0281977276859208],
  ['=POISSON.DIST(1000,1000,TRUE)', 0.508409367168506],
  ['=POISSON.DIST(80,120.5,TRUE)', 5.58361568777474e-5],
  ['=POISSON.DIST(110,2.5,TRUE)', 1],
  ['=POISSON(150,150,FALSE)', 0.0325554094568366],
  ['=HYPGEOM.DIST(500,1000,5000,10000,TRUE)', 0.513294714980647],
  ['=HYPGEOM.DIST(560,700,900,1200,TRUE)', 0.999999109932659],
  ['=HYPGEOM.DIST(1,50,30,2000,TRUE)', 0.828548161441936],
  ['=HYPGEOMDIST(500,1000,5000,10000)', 0.026589429961294],
  ['=NEGBINOM.DIST(20000,200,0.01,TRUE)', 0.565751147798814],
  ['=NEGBINOM.DIST(5000,3,0.001,TRUE)', 0.875726690277146],
  ['=NEGBINOMDIST(20000,200,0.01)', 0.00027777667026435],
  // Excel's results at its limit for the number of trials
  ['=BINOM.INV(2147483646,0.3,0.5)', 644245094],
  ['=BINOM.INV(2147483647,0.3,0.5)', '#NUM!'],
  ['=BINOM.DIST.RANGE(2147483646,0.3,2)', 0],
  ['=BINOM.DIST.RANGE(2147483647,0.3,2)', '#NUM!'],
  // arguments
  ['=SUM(BINOM.DIST(B1:B3,12000,0.05,FALSE))', 0.0402408924805039],
  ['=BINOM.DIST(B2,12000.9,"0.05",1)', 0.510859092198493],
  ['=BINOM.DIST(B4,2000,0.001,FALSE)', 0.1351999253975],
  ['=BINOM.DIST(-1,12000,0.05,TRUE)', '#NUM!'],
  ['=BINOM.DIST(12001,12000,0.05,TRUE)', '#NUM!'],
  ['=BINOM.DIST(600,12000,1.5,TRUE)', '#NUM!'],
  ['=BINOM.DIST.RANGE(12000,0.05,620,580)', '#NUM!'],
  ['=HYPGEOM.DIST(500,1000,5000,900,TRUE)', '#NUM!'],
  ['=POISSON.DIST(200,"many",TRUE)', '#VALUE!'],
  ['=BINOM.DIST(600,1/0,0.05,TRUE)', '#DIV/0!'],
  // the builtin function
  ['=BINOM.DIST(6,10,0.5,FALSE)', 0.205078125],
  ['=BINOM.INV(6,0.5,0.75)', 4],
]

describe('distributions with large samples', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }
  const valueAt = (row: number) =>
    api.getActiveWorkbook()!.getActiveSheet().getSheet().getCellRaw(row, 0)?.v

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
    installed = installLargeSamples({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('B1:B3').setValues([[580], [600], [620]])
    formulas.forEach(([f], row) => sheet.getRange(row, 0, 1, 1).setValue({ f }))
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => {
    installed.dispose()
    univer.dispose()
  })

  it.each(formulas.map(([f, expected], row) => [f, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      const value = valueAt(row)
      if (typeof expected === 'string') expect(value).toBe(expected)
      // The engine keeps 12 digits.
      else expect(Math.abs(Number(value) - expected)).toBeLessThanOrEqual(1e-11 * expected)
    },
  )
})
