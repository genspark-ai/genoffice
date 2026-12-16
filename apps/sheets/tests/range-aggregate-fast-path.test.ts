/**
 * SUM, COUNT and AVERAGE folded over their ranges (installRangeAggregateFastPath)
 * answer exactly what the stock engine does: two sessions over the same cells,
 * one stock and one folded, compute the same formulas.
 */
import { CellValueType, LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installRangeAggregateFastPath } from '../src/renderer/reference-read-fast-path'

const settle = () => new Promise((resolve) => setTimeout(resolve, 1500))

/** every kind of cell a range can hold */
function dataCells(): Record<number, Record<number, Record<string, unknown>>> {
  return {
    0: {
      0: { v: 1, t: CellValueType.NUMBER },
      1: { v: 0.1, t: CellValueType.NUMBER },
      2: { v: 'text', t: CellValueType.STRING },
    },
    1: {
      0: { v: 0.2, t: CellValueType.NUMBER, s: 'pct' },
      1: { v: '5', t: CellValueType.STRING },
      2: { v: 1, t: CellValueType.BOOLEAN },
    },
    2: {
      // a number formatted as text counts as text
      0: { v: 7, t: CellValueType.NUMBER, s: 'txt' },
      1: { v: 3 },
      2: { v: '4' },
    },
    3: {
      0: { v: -2.75, t: CellValueType.NUMBER },
      1: { v: '', t: CellValueType.STRING },
      2: { v: 'TRUE' },
    },
    4: {
      0: { v: 9007199254740991, t: CellValueType.NUMBER },
      1: { v: 0.3, t: CellValueType.NUMBER },
      2: { p: richText('12') },
    },
    5: {
      0: { v: 1e308, t: CellValueType.NUMBER },
      1: { v: 1e308, t: CellValueType.NUMBER },
      2: { v: 1, t: CellValueType.NUMBER },
    },
    6: {
      0: { v: '#DIV/0!', t: CellValueType.STRING },
      1: { v: 2, t: CellValueType.NUMBER },
      2: { v: '#N/A' },
    },
  }
}

function richText(text: string): unknown {
  return {
    id: 'd',
    body: { dataStream: `${text}\r\n`, textRuns: [], paragraphs: [{ startIndex: text.length }] },
    documentStyle: {},
  }
}

const FORMULAS = [
  '=SUM(A1:C4)',
  '=SUM(A1:A4)',
  '=SUM(B1:B5)',
  '=SUM(A1:C5)',
  '=SUM(A1:C6)',
  '=SUM(A6:B6)',
  '=SUM(A6:C6, A1)',
  '=SUM(A1:C7)',
  '=SUM(B7:C7)',
  '=SUM(A1:A2, "3", TRUE, B1:B2)',
  '=SUM(A1:C4, Other!A1:B2)',
  '=SUM(A10:C12)',
  '=SUM(A1:C4)+SUM(A1:A2)*2',
  '=COUNT(A1:C4)',
  '=COUNT(A1:C7)',
  '=COUNT(A1:C4, "x", 1, Other!A1:B2)',
  '=COUNT(A10:B11)',
  '=AVERAGE(A1:C4)',
  '=AVERAGE(A1:C5)',
  '=AVERAGE(A1:C7)',
  '=AVERAGE(A10:B11)',
  '=AVERAGE(B1:B2, 4, Other!A1:B2)',
  '=AVERAGE(C1:C4)',
]

interface Session {
  results(): { v: unknown; t: unknown }[]
  dispose(): void
}

async function session(folded: boolean): Promise<Session> {
  const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1', 's2'],
    styles: { pct: { n: { pattern: '0%' } }, txt: { n: { pattern: '@' } } },
    sheets: {
      s1: { id: 's1', name: 'Data', rowCount: 40, columnCount: 8, cellData: dataCells() },
      s2: {
        id: 's2',
        name: 'Other',
        rowCount: 10,
        columnCount: 4,
        cellData: {
          0: { 0: { v: 10, t: CellValueType.NUMBER }, 1: { v: 'x', t: CellValueType.STRING } },
          1: { 0: { v: 0.7, t: CellValueType.NUMBER } },
        },
      },
    },
  })
  await settle()
  const fold = folded ? installRangeAggregateFastPath({ univer } as never) : null
  const api = FUniver.newAPI(univer)
  const sheet = api.getActiveWorkbook()!.getSheetByName('Data')!
  // The engine caches parsed formulas process-wide, function executors
  // included: the folded session spells its functions in lower case so it
  // parses its own instead of reusing the stock session's.
  FORMULAS.forEach((formula, index) =>
    sheet
      .getRange(`H${index + 1}`)
      .setFormula(
        folded
          ? formula.replace(/\b(SUM|COUNT|AVERAGE)\(/g, (name) => name.toLowerCase())
          : formula,
      ),
  )
  await settle()
  return {
    results: () =>
      FORMULAS.map((_, index) => {
        const cell = sheet.getRange(`H${index + 1}`).getCellData()
        return { v: cell?.v, t: cell?.t }
      }),
    dispose: () => {
      fold?.dispose()
      univer.dispose()
    },
  }
}

describe('SUM, COUNT and AVERAGE over folded ranges', () => {
  let stock: Session
  let folded: Session

  beforeAll(async () => {
    stock = await session(false)
    folded = await session(true)
  }, 45_000)

  afterAll(() => {
    stock.dispose()
    folded.dispose()
  })

  it('answer every formula exactly as the stock engine does', () => {
    const expected = stock.results()
    const actual = folded.results()
    FORMULAS.forEach((formula, index) => {
      expect({ formula, ...actual[index] }).toEqual({ formula, ...expected[index] })
    })
  })

  it('computed something, errors included (the comparison is not vacuous)', () => {
    const values = stock.results().map((result) => result.v)
    expect(values.every((value) => value !== undefined && value !== null)).toBe(true)
    expect(values).toContain('#DIV/0!')
    expect(values).toContain('#NUM!')
  })
})
