import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installEmptyArgumentFix } from '../src/renderer/empty-arguments'
import { installLookupArrayVectorFix } from '../src/renderer/lookup-vector'
import type { UniverRuntime } from '../src/renderer/univer-state'

const columns: Record<string, (number | string | null)[]> = {
  B: [10, 20, 20, 20, 30, 30, 40],
  C: ['s1', 's2', 's3', 's4', 's5', 's6', 's7'],
  D: ['a', 'b', 'b', 'c'],
  E: [10, 20, null, 20, 30],
  F: [10, 20, 'x', 20, 30],
  G: [40, 30, 30, 20, 20, 20, 10],
  H: ['apple', 'banana', 'cherry'],
}

/// J1:P2 has B and C across.
const formulas: [formula: string, expected: number | string][] = [
  // the last of several equal values
  ['=MATCH(20,B1:B7,1)', 4],
  ['=MATCH(20,B:B)', 4],
  ['=MATCH(30,B:B)', 6],
  ['=VLOOKUP(20,B:C,2)', 's4'],
  ['=VLOOKUP(20,B:C,2,TRUE)', 's4'],
  ['=HLOOKUP(20,J1:P2,2)', 's4'],
  ['=LOOKUP(20,B:B,C:C)', 's4'],
  ['=LOOKUP(30,B1:C7)', 's6'],
  ['=LOOKUP(1,1/(B1:B7=20),C1:C7)', 's4'],
  ['=MATCH("b",D:D,1)', 3],
  ['=MATCH("B",D:D,1)', 3],
  ['=SUMPRODUCT(MATCH(B1:B3,B1:B7))', 9],
  // an empty cell or another type in between doesn't matter
  ['=MATCH(20,E1:E5,1)', 4],
  ['=MATCH(20,F:F,1)', 4],
  // the last one that is smaller
  ['=MATCH(25,B:B)', 4],
  ['=VLOOKUP(35,B:C,2)', 's6'],
  ['=MATCH(999,B:B)', 7],
  ['=MATCH(5,B:B)', '#N/A'],
  ['=VLOOKUP(5,B:C,2)', '#N/A'],
  ['=MATCH("blueberry",H:H,1)', 2],
  ['=MATCH("zzz",H:H)', 3],
  ['=LOOKUP("zzz",H:H)', 'cherry'],
  ['=MATCH(5,H:H,1)', '#N/A'],
  // from large to small: the first equal value or the last greater one
  ['=MATCH(20,G:G,-1)', 4],
  ['=MATCH(30,G:G,-1)', 2],
  ['=MATCH(25,G:G,-1)', 3],
  ['=MATCH(-99,G1:G9,-1)', 7],
  ['=MATCH(999,G:G,-1)', '#N/A'],
  ['=MATCH("b",{"d","c","b","a"},-1)', 3],
  ['=MATCH("bb",{"d","c","b","a"},-1)', 2],
  // an exact match is still the first one
  ['=MATCH(20,B:B,0)', 2],
  ['=VLOOKUP(20,B:C,2,FALSE)', 's2'],
  // errors stay the same
  ['=MATCH(1/0,B:B)', '#DIV/0!'],
  ['=MATCH(20,B1:C7)', '#N/A'],
  ['=VLOOKUP(20,B:C,3)', '#REF!'],
]

describe('lookups in a sorted list', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }[]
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
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 50, columnCount: 16, cellData: {} } },
    })
    const runtime = { univer } as unknown as UniverRuntime
    installed = [installEmptyArgumentFix(runtime), installLookupArrayVectorFix(runtime)]
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    for (const [column, values] of Object.entries(columns)) {
      values.forEach((value, i) => {
        if (value !== null) sheet.getRange(`${column}${i + 1}`).setValue(value)
      })
    }
    sheet.getRange('J1:P2').setValues([columns.B!, columns.C!] as (number | string)[][])
    formulas.forEach(([f], row) => sheet.getRange(row, 0, 1, 1).setValue({ f }))
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => {
    installed.forEach((fix) => fix.dispose())
    univer.dispose()
  })

  it.each(formulas.map(([f, expected], row) => [f, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      expect(valueAt(row)?.v).toBe(expected)
    },
  )
})
