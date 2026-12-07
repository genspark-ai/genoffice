/**
 * LOOKUP over a two-dimensional lookup_vector still answers from
 * result_vector, the way Excel reduces the range. The engine's array form
 * (first column in, LAST column out) is what the fix replaces.
 */
import { describe, expect, it } from 'vitest'

import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'

import { installLookupArrayVectorFix } from '../src/renderer/lookup-vector'
import type { UniverRuntime } from '../src/renderer/univer-state'

const settle = (ms = 700) => new Promise((resolve) => setTimeout(resolve, ms))

/// L!A2:A11 = 1..10, B = labels, C left empty (the reporter's shape: the middle
/// column of the lookup range holds text, the third nothing at all), E = 110..200.
async function session() {
  const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1', 's2'],
    sheets: {
      s1: { id: 's1', name: 'S1', rowCount: 30, columnCount: 10, cellData: {} },
      s2: { id: 's2', name: 'L', rowCount: 30, columnCount: 10, cellData: {} },
    },
  } as never)
  await settle()
  const api = FUniver.newAPI(univer)
  const wb = api.getActiveWorkbook()!
  const sheet = wb.getSheetByName('S1')!
  const data = wb.getSheetByName('L')!
  for (let i = 1; i <= 10; i++) {
    data.getRange(`A${i + 1}`).setValue(i)
    data.getRange(`B${i + 1}`).setValue(`name${i}`)
    data.getRange(`E${i + 1}`).setValue(100 + i * 10)
  }
  await settle()
  return { univer, sheet }
}

describe('LOOKUP with a 2-D lookup_vector', () => {
  it('answers from result_vector like Excel', async () => {
    const { univer, sheet } = await session()
    const fix = installLookupArrayVectorFix({ univer } as unknown as UniverRuntime)
    await settle(200)

    sheet.getRange('A1').setValue(7)
    sheet.getRange('B1').setFormula('=LOOKUP(A1,L!A2:A11,L!E2:E11)')
    sheet.getRange('C1').setFormula('=LOOKUP(A1,L!A2:C11,L!E2:E11)')
    sheet.getRange('D1').setFormula('=LOOKUP(A1,L!A2:C11)')
    sheet.getRange('F1').setFormula('=LOOKUP(3,L!A2:C11,L!E2:E11)')
    sheet.getRange('G1').setFormula('=LOOKUP(99,L!A2:C11,L!E2:E11)')
    await settle()

    // The 1-D range was already right and must stay right.
    expect(sheet.getRange('B1').getValue()).toBe(170)
    // The reported shape: was 0 (column C, empty), Excel answers from E.
    expect(sheet.getRange('C1').getValue()).toBe(170)
    // Exact hit in the middle of the range.
    expect(sheet.getRange('F1').getValue()).toBe(130)
    // Past the last value LOOKUP keeps the last entry.
    expect(sheet.getRange('G1').getValue()).toBe(200)
    // Array form (no result_vector) keeps the builtin answer: first column in,
    // last column out — C is empty there, so 0, as Excel also returns.
    expect(sheet.getRange('D1').getValue()).toBe(0)

    fix.dispose()
    univer.dispose()
  }, 40_000)

  it('leaves the engine untouched when the fix is not installed', async () => {
    const { univer, sheet } = await session()
    sheet.getRange('A1').setValue(7)
    sheet.getRange('C1').setFormula('=LOOKUP(A1,L!A2:C11,L!E2:E11)')
    await settle()
    // Pins the behaviour the fix corrects, so a registry change that makes the
    // wrapper redundant shows up here rather than silently rotting.
    expect(sheet.getRange('C1').getValue()).toBe(0)
    univer.dispose()
  }, 40_000)
})
