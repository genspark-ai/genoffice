import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installEmptyArgumentFix } from '../src/renderer/empty-arguments'
import type { UniverRuntime } from '../src/renderer/univer-state'

/// B1:C4 has the numbers 10, 20, 30, 40 with the tenfold beside them, and E1:H2
/// the same across. E4:E6 is empty, FALSE and 0, with 1, 2 and 3 beside it. D1 is
/// empty.
const formulas: [formula: string, expected: number | string][] = [
  // not there, as with FALSE
  ['=VLOOKUP(25,B1:C4,2,)', '#N/A'],
  ['=VLOOKUP(25,B1:C4,2,D1)', '#N/A'],
  ['=VLOOKUP(25,B1:C4,{1,2},)', '#N/A'],
  ['=HLOOKUP(25,E1:H2,2,)', '#N/A'],
  ['=HLOOKUP(25,E1:H2,2,D1)', '#N/A'],
  ['=MATCH(25,B1:B4,)', '#N/A'],
  ['=MATCH(25,B1:B4,D1)', '#N/A'],
  // there
  ['=VLOOKUP(30,B1:C4,2,)', 300],
  ['=SUM(VLOOKUP(30,B1:C4,{1,2},))', 330],
  ['=HLOOKUP(30,E1:H2,2,)', 300],
  ['=MATCH(30,B1:B4,)', 3],
  // left out: the next smaller value, as before
  ['=VLOOKUP(25,B1:C4,2)', 200],
  ['=HLOOKUP(25,E1:H2,2)', 200],
  ['=MATCH(25,B1:B4)', 2],
  // given
  ['=VLOOKUP(25,B1:C4,2,TRUE)', 200],
  ['=VLOOKUP(25,B1:C4,2,FALSE)', '#N/A'],
  ['=VLOOKUP(25,B1:C4,2,1)', 200],
  ['=MATCH(25,B1:B4,1)', 2],
  ['=MATCH(25,B1:B4,0)', '#N/A'],
  // an empty value is 0, and rows without a value are never found
  ['=VLOOKUP(D1,B1:C9,2,FALSE)', '#N/A'],
  ['=VLOOKUP(,B1:C9,2,FALSE)', '#N/A'],
  ['=VLOOKUP(0,B1:C9,2,FALSE)', '#N/A'],
  ['=VLOOKUP(FALSE,B1:C9,2,FALSE)', '#N/A'],
  ['=VLOOKUP("",B1:C9,2,FALSE)', '#N/A'],
  ['=IFERROR(VLOOKUP(D1,B:C,2,FALSE),"none")', 'none'],
  ['=HLOOKUP(D1,D1:H2,2,FALSE)', '#N/A'],
  // a cell with a 0 or FALSE is
  ['=VLOOKUP(D1,E4:F6,2,FALSE)', 3],
  ['=VLOOKUP(0,E4:F6,2,FALSE)', 3],
  ['=VLOOKUP(FALSE,E4:F6,2,FALSE)', 2],
  ['=VLOOKUP(D1,{"",1;FALSE,2;0,3},2,FALSE)', 3],
  ['=VLOOKUP("",{0,1;FALSE,2;"",3},2,FALSE)', 3],
  ['=HLOOKUP(D1,{"",FALSE,0;1,2,3},2,FALSE)', 3],
  // R1C1 for FALSE
  ['=INDIRECT("R1C2",)', 10],
  ['=INDIRECT("R1C2",FALSE)', 10],
  ['=INDIRECT("B1")', 10],
  // Microsoft's examples
  ['=ADDRESS(1,1,,,"Sheet2")', 'Sheet2!$A$1'],
  ['=ADDRESS(2,3)', '$C$2'],
  ['=ADDRESS(2,3,2)', 'C$2'],
  ['=ADDRESS(2,3,2,FALSE)', 'R2C[3]'],
  // an empty cell isn't an empty argument
  ['=ADDRESS(2,3,D1)', '#VALUE!'],
]

describe('empty arguments', () => {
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
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 50, columnCount: 9, cellData: {} } },
    })
    installed = installEmptyArgumentFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    const numbers = [10, 20, 30, 40]
    sheet.getRange('B1:C4').setValues(numbers.map((n) => [n, n * 10]))
    sheet.getRange('E1:H2').setValues([numbers, numbers.map((n) => n * 10)])
    sheet.getRange('E5:F6').setValues([
      [false, 2],
      [0, 3],
    ])
    sheet.getRange('F4').setValue(1)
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
