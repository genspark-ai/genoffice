import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import {
  ArrayValueObject,
  ErrorValueObject,
  NullValueObject,
  NumberValueObject,
  StringValueObject,
  UniverFormulaEnginePlugin,
} from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { coerceNullResult, installFormulaNullResultFix } from '../src/renderer/formula-null-result'
import type { UniverRuntime } from '../src/renderer/univer-state'

describe('coerceNullResult', () => {
  it('turns a scalar null result into 0', () => {
    const result = coerceNullResult(NullValueObject.create())
    expect(result).toBeInstanceOf(NumberValueObject)
    expect((result as NumberValueObject).getValue()).toBe(0)
  })

  // `=Sheet2!B3` where B3 holds no value: Excel shows 0 (serial 0 under a
  // date format renders 1900/1/0), a NullValueObject root left the cell
  // blank.
  it('turns a single-cell reference resolving to an empty cell into 0', () => {
    const reference = {
      isReferenceObject: () => true,
      getRangePosition: () => ({ startRow: 2, endRow: 2, startColumn: 1, endColumn: 1 }),
      getFirstCell: () => NullValueObject.create(),
    }
    const result = coerceNullResult(reference)
    expect(result).toBeInstanceOf(NumberValueObject)
    expect((result as NumberValueObject).getValue()).toBe(0)
  })

  it('leaves multi-cell and value-bearing references alone', () => {
    const multi = {
      isReferenceObject: () => true,
      getRangePosition: () => ({ startRow: 0, endRow: 4, startColumn: 1, endColumn: 1 }),
      getFirstCell: () => NullValueObject.create(),
    }
    expect(coerceNullResult(multi)).toBe(multi)
    const filled = {
      isReferenceObject: () => true,
      getRangePosition: () => ({ startRow: 2, endRow: 2, startColumn: 1, endColumn: 1 }),
      getFirstCell: () => NumberValueObject.create(7),
    }
    expect(coerceNullResult(filled)).toBe(filled)
  })

  it('leaves real values, errors, arrays, and references alone', () => {
    const number = NumberValueObject.create(42)
    expect(coerceNullResult(number)).toBe(number)
    const text = StringValueObject.create('NA')
    expect(coerceNullResult(text)).toBe(text)
    const error = ErrorValueObject.create('#DIV/0!' as never)
    expect(coerceNullResult(error)).toBe(error)
    const array = ArrayValueObject.createByArray([[null, 1]])
    expect(coerceNullResult(array)).toBe(array)
    expect(coerceNullResult(null)).toBe(null)
    expect(coerceNullResult(undefined)).toBe(undefined)
  })
})

/// B1:C3 is a list: Ann has 10 points, Bob none yet, and Cem 20.
const formulas: [formula: string, expected: number | string][] = [
  ['=VLOOKUP("Ann",B1:C3,2,FALSE)', 10],
  ['=VLOOKUP("Bob",B1:C3,2,FALSE)', 0],
  ['=HLOOKUP("Bob",E1:G2,2,FALSE)', 0],
  ['=INDEX(C1:C3,MATCH("Bob",B1:B3,0))', 0],
  ['=IFERROR(VLOOKUP("Bob",B1:C3,2,FALSE),"-")', 0],
  ['=IFERROR(VLOOKUP("Dan",B1:C3,2,FALSE),"-")', '-'],
  ['=IFNA(C2,"-")', 0],
  ['=IF(B2="Bob",C2,"-")', 0],
  ['=IF(B2="Ann",1,C2)', 0],
  // the empty cell counts in the average now, like the 0 that Excel shows
  ['=AVERAGE(A1:A2)', 5],
  // still empty inside of a formula
  ['=VLOOKUP("Bob",B1:C3,2,FALSE)&""', ''],
  ['=IF(B2="Bob",C2,"-")=""', 1],
]

describe('an empty cell as the result of a function', () => {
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
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 40, columnCount: 8, cellData: {} } },
    })
    installed = installFormulaNullResultFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('B1:B3').setValues([['Ann'], ['Bob'], ['Cem']])
    sheet.getRange('C1').setValue(10)
    sheet.getRange('C3').setValue(20)
    sheet.getRange('E1:G1').setValues([['Ann', 'Bob', 'Cem']])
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
