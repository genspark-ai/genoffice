import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { buildLabelMatrix, type ConsolidateArea } from '../src/renderer/consolidate'

type SourceRow = readonly [label: string, value: string | number | null]

const sources: Record<string, readonly SourceRow[]> = {
  Q1: [
    ['North', 10],
    ['South', 4],
    ['East', 6],
    ['East', 'n/a'],
    ['West', null],
    ['Dock', 0],
    ['Peak', 1e308],
    ['East*', 100],
    ['>5', 20],
    ['Q?', 30],
    ['Acme', 100],
    ['ACME', 50],
    ['Globex', 100],
  ],
  Q2: [
    ['North', null],
    ['South', 6],
    ['East', 3],
    ['Dock', -8],
    ['Lake', 7],
    ['Peak', 5e307],
    ['Eastern', 50],
    ['Q1', 40],
    ['acme', 30],
    ['globex', 50],
  ],
}

// Worked out by hand from the rows above.
const expected = [
  { label: 'North', sum: 10, count: 1, average: 10 }, // blank in Q2
  { label: 'South', sum: 10, count: 2, average: 5 },
  { label: 'East', sum: 9, count: 3, average: 4.5 }, // repeated in Q1, once as text
  { label: 'West', sum: 0, count: 0, average: 0 }, // only a blank cell
  { label: 'Dock', sum: -8, count: 2, average: -4 }, // zero is a value
  { label: 'Peak', sum: 1.5e308, count: 2, average: 7.5e307 }, // as large as numbers get
  // a label is the text it is, not a pattern or a comparison
  { label: 'East*', sum: 100, count: 1, average: 100 },
  { label: '>5', sum: 20, count: 1, average: 20 },
  { label: 'Q?', sum: 30, count: 1, average: 30 },
  // one label in several spellings, within an area and across areas
  { label: 'Acme', sum: 180, count: 3, average: 60 },
  { label: 'Globex', sum: 150, count: 2, average: 75 },
  { label: 'Lake', sum: 7, count: 1, average: 7 }, // missing from Q1
  { label: 'Eastern', sum: 50, count: 1, average: 50 },
  { label: 'Q1', sum: 40, count: 1, average: 40 },
]

const targets = { sum: 0, count: 3, average: 6 } as const
const functions = ['sum', 'count', 'average'] as const

describe('consolidate by labels evaluates in the formula engine', () => {
  let univer: Univer
  let api: FUniver

  beforeAll(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    const sheet = (id: string, name: string) => ({
      id,
      name,
      rowCount: 40,
      columnCount: 10,
      cellData: {},
    })
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['out', 'q1', 'q2'],
      sheets: { out: sheet('out', 'Out'), q1: sheet('q1', 'Q1'), q2: sheet('q2', 'Q2') },
    })
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const workbook = api.getActiveWorkbook()!
    const areas: ConsolidateArea[] = []
    for (const [sheetName, rows] of Object.entries(sources)) {
      areas.push({ sheetName, startRow: 0, startColumn: 0, rows: rows.length, columns: 2 })
      const source = workbook.getSheetByName(sheetName)!
      rows.forEach(([label, value], row) => {
        source.getRange(row, 0).setValue(label)
        if (value !== null) source.getRange(row, 1).setValue(value)
      })
    }
    const labels = Object.values(sources).map((rows) => rows.map(([label]) => label))
    const out = workbook.getSheetByName('Out')!
    for (const fn of functions) {
      const target = { row: 0, column: targets[fn] }
      const matrix = buildLabelMatrix(fn, areas, labels, target)
      if (typeof matrix === 'string') throw new Error(matrix)
      matrix.forEach((line, row) => {
        out.getRange(row, target.column).setValue(line[0]!.v!)
        out.getRange(row, target.column + 1).setFormula(line[1]!.f!)
      })
    }
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => univer.dispose())

  it.each(functions)('%s', (fn) => {
    const out = api.getActiveWorkbook()!.getSheetByName('Out')!
    const actual = expected.map((_row, row) => [
      out.getRange(row, targets[fn]).getCellData()?.v,
      out.getRange(row, targets[fn] + 1).getCellData()?.v,
    ])
    expect(actual).toEqual(expected.map((row) => [row.label, row[fn]]))
    // No row past the last label: a second spelling would add one and count its values twice.
    expect(out.getRange(expected.length, targets[fn]).getCellData()?.v).toBeUndefined()
  })
})
