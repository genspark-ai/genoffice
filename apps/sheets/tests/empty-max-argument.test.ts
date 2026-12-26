import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installEmptyMaxArgumentFix } from '../src/renderer/empty-max-argument'
import type { UniverRuntime } from '../src/renderer/univer-state'

/// B1:B2 are the names a and b, and C1:C2 their numbers. The one of b is empty.
/// D1 is a salary.
const TAX = '*{0.03,0.1,0.2}-{0,210,1410}'
const formulas: [formula: string, expected: number][] = [
  ['=MAX(-5,)', 0],
  ['=MAX(,-5)', 0],
  ['=MAX(5,)', 5],
  ['=MAX(-5,,-7)', 0],
  ['=MIN(5,)', 0],
  ['=MIN(-5,)', -5],
  ['=MAX(-5)', -5],
  ['=MIN(5)', 5],
  // no tax for 4,000, and 90 for 8,000
  [`=ROUND(MAX((D1-5000)${TAX},),2)`, 0],
  [`=ROUND(MAX((8000-5000)${TAX},),2)`, 90],
  ['=IF(MAX(-5,)=0,1,2)', 1],
  ['=MAX(MIN(5,),-5)', 0],
  // empty cells don't count
  ['=MAX(-5,C2)', -5],
  ['=MIN(5,C2)', 5],
  ['=MIN(5,C1:C2)', 5],
  ['=MIN(5,INDEX(C1:C2,2))', 5],
  ['=MIN(5,XLOOKUP("b",B1:B2,C1:C2))', 5],
  ['=MIN(5,XLOOKUP("b",B1:B2,C1:C2),)', 0],
]

describe('an empty argument of MAX and MIN', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }
  const valueAt = (row: number) =>
    api.getActiveWorkbook()!.getActiveSheet().getSheet().getCellRaw(row, 0)
  const settle = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

  beforeAll(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 40, columnCount: 5, cellData: {} } },
    })
    installed = installEmptyMaxArgumentFix({ univer } as unknown as UniverRuntime)
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('B1:B2').setValues([['a'], ['b']])
    sheet.getRange('C1').setValue(9)
    sheet.getRange('D1').setValue(4000)
    formulas.forEach(([f], row) => sheet.getRange(row, 0, 1, 1).setValue({ f }))
    await settle(1500)
  }, 30_000)

  afterAll(() => {
    installed.dispose()
    univer.dispose()
  })

  it.each(formulas.map(([f, expected], row) => [f, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      expect(valueAt(row)?.v).toBe(expected)
    },
  )

  it('is still 0 in the next calculation', async () => {
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    const row = formulas.findIndex(([f]) => f.includes('D1'))
    sheet.getRange('D1').setValue(8000)
    await settle(700)
    expect(valueAt(row)?.v).toBe(90)
    sheet.getRange('D1').setValue(3000)
    await settle(700)
    expect(valueAt(row)?.v).toBe(0)
  })
})
