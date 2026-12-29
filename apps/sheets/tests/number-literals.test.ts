import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installNumberLiterals, shortenNumbers } from '../src/renderer/number-literals'
import type { UniverRuntime } from '../src/renderer/univer-state'

/// B1:B3 are 1, 2 and 3, and C1:C3 are ten times as much.
const formulas: [formula: string, expected: number | string][] = [
  ['=IF(B1>0.50,"yes","no")', 'yes'],
  ['=IF(B1=1.0,"yes","no")', 'yes'],
  ['=IF(B1>=.5,"yes","no")', 'yes'],
  ['=IF(B1>-0.50,"yes","no")', 'yes'],
  ['=IF(B1=+1.0,"yes","no")', 'yes'],
  ['=IF(B1>1e3,"yes","no")', 'no'],
  ['=1.50E+2+1', 151],
  ['=IF(B1=001,"yes","no")', 'yes'],
  ['=IF(B1>0.0000001,"yes","no")', 'yes'],
  ['=IF(B1>50.0%,"yes","no")', 'yes'],
  ['=VLOOKUP(2.0,B1:C3,2,FALSE)', 20],
  ['=SUM((B1:B3>1.50)*C1:C3)', 50],
  ['=SUM({1.50,2},.5)', 4],
  ['=B1&" of "&3.00', '1 of 3'],
  // Texts stay as they are.
  ['=LEN("1.50")', 4],
  ['="1.50"&""', '1.50'],
  ['=IF(B1="1.0","yes","no")', 'no'],
  ['=INDEX({1.50,"1.50"},2)&""', '1.50'],
]

describe('numbers in formulas', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }
  const cellAt = (row: number) =>
    api.getActiveWorkbook()!.getActiveSheet().getSheet().getCellRaw(row, 0)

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
    installed = installNumberLiterals({ univer } as unknown as UniverRuntime)
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('B1:C3').setValues([
      [1, 10],
      [2, 20],
      [3, 30],
    ])
    formulas.forEach(([f], row) => sheet.getRange(row, 0, 1, 1).setValue({ f }))
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => {
    installed.dispose()
    univer.dispose()
  })

  it.each(formulas.map(([f, expected], row) => [f, expected, row] as const))(
    '%s is %s',
    (formula, expected, row) => {
      expect(cellAt(row)?.v).toBe(expected)
      expect(cellAt(row)?.f).toBe(formula)
    },
  )

  it.each(['"0.50"', '#DIV/0!', 'TRUE', 'Infinity', '0x10', '1.2.3', '2.50x'])(
    'leaves %s alone',
    (token) => {
      expect(shortenNumbers(token)).toBe(token)
    },
  )
})
