import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installOffsetFix } from '../src/renderer/offset-function'
import type { UniverRuntime } from '../src/renderer/univer-state'

/// B1:F6 has 11 to 15 in the first row, 21 to 25 in the second one and so on. H1 is
/// 2.5.
const formulas: [formula: string, expected: number | string][] = [
  // the fraction is cut off, also below 0
  ['=OFFSET(B1,1.5,0)', 21],
  ['=OFFSET(C4,-2.3,-1.8)', 21],
  ['=SUM(OFFSET(B1,0,0,2.5,1))', 32],
  ['=SUM(OFFSET(B1,0,0,1,3.99))', 36],
  ['=SUM(OFFSET(B4,0,0,-2.5,1))', 72],
  ['=SUM(OFFSET(B1,0,0,COUNT(B1:B5)/2,1))', 32],
  ['=SUM(OFFSET(B1,0,0,H1,1))', 32],
  ['=SUM(OFFSET(B1,0,0,"2.5",1))', 32],
  ['=ROWS(OFFSET(B1:D6,1.5,0.2,4.9,2.3))', 4],
  ['=COLUMNS(OFFSET(B1:D6,1.5,0.2,4.9,2.3))', 2],
  ['=ROW(OFFSET(B1,3.7,2.2))', 4],
  ['=COLUMN(OFFSET(B1,3.7,2.2))', 4],
  // below 1 is one column, but 0 is none
  ['=SUM(OFFSET(B1,0,0,3,0.9))', 63],
  ['=SUM(OFFSET(B1,0,0,3,0))', '#REF!'],
  // whole numbers as before
  ['=SUM(OFFSET(B1,1,1,2,2))', 110],
  ['=SUM(OFFSET(B1:B3,0,1))', 66],
  ['=SUM(OFFSET(B1:B3,0,1,,2))', 135],
  ['=SUM(OFFSET(B4,0,0,-3,1))', 93],
  ['=OFFSET(B1,-1,0)', '#REF!'],
  ['=OFFSET(B1,"x",0)', '#VALUE!'],
  ['=OFFSET(B1,1/0,0)', '#DIV/0!'],
]

describe('OFFSET', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }
  const valueAt = (row: number) =>
    api.getActiveWorkbook()!.getActiveSheet().getSheet().getCellRaw(row, 0)

  beforeAll(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 40, columnCount: 9, cellData: {} } },
    })
    installed = installOffsetFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    const rows = [1, 2, 3, 4, 5, 6]
    sheet.getRange('B1:F6').setValues(rows.map((r) => [1, 2, 3, 4, 5].map((c) => r * 10 + c)))
    sheet.getRange('H1').setValue(2.5)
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
      expect(valueAt(row)?.v).toBe(expected)
    },
  )
})
