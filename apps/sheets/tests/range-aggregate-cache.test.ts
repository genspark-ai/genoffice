import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { ArrayValueObject, UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import '@univerjs/engine-formula/facade'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { installRangeAggregateCache } from '../src/renderer/range-aggregate-cache'

const ROWS = 50

describe('formulas that read the same range', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }
  const sheet = () => api.getActiveWorkbook()!.getActiveSheet()
  const column = (index: number) =>
    Array.from({ length: ROWS }, (_, row) => sheet().getSheet().getCellRaw(row, index)?.v)

  /** 1 to 50 in column A, and the formulas in each row of the next columns. */
  const enter = (formulas: string[]) =>
    sheet()
      .getRange(0, 1, ROWS, formulas.length)
      .setValues(
        Array.from({ length: ROWS }, (_, row) =>
          formulas.map((f) => ({ f: f.replaceAll('#', String(row + 1)) })),
        ),
      )

  beforeEach(() => {
    installed = installRangeAggregateCache()
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    const cellData = Object.fromEntries(
      Array.from({ length: ROWS }, (_, row) => [row, { 0: { v: row + 1 } }]),
    )
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Data', cellData } },
    })
    api = FUniver.newAPI(univer)
  })

  afterEach(() => {
    vi.restoreAllMocks()
    installed.dispose()
    univer.dispose()
  })

  it('go through its cells once for each function', async () => {
    const functions = ['SUM', 'STDEV', 'VAR.P', 'MEDIAN']
    enter(functions.map((name) => `=${name}($A$1:$A$50)+A#`))
    const lastSum = () => column(1).at(-1)
    await vi.waitFor(() => expect(lastSum()).toBe(1325), 10_000)

    const iterator = vi.spyOn(ArrayValueObject.prototype, 'iterator')
    sheet().getRange('A1').setValue(101)
    await vi.waitFor(() => expect(lastSum()).toBe(1425), 10_000)

    const rows = iterator.mock.contexts.map((array) => (array as ArrayValueObject).getRowCount())
    expect(rows.filter((count) => count === ROWS)).toHaveLength(functions.length)
  }, 20_000)

  it('have the same results as before, also after the next edits', async () => {
    const range = '$A$1:$A$50'
    const names = ['SUM', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'MEDIAN', 'AVERAGE']
    enter(names.map((name) => `=${name}(${range})`))
    const expectResults = (results: unknown[]) =>
      vi.waitFor(() => {
        for (const [i, result] of results.entries()) {
          expect(new Set(column(1 + i))).toEqual(new Set([result]))
        }
      }, 10_000)
    await expectResults([1275, 50, 50, 50, 1, 25.5, 25.5])

    sheet().getRange('A1').setValue('text')
    sheet().getRange('A2').setValue(-3)
    sheet().getRange('A50').setValue(true)
    await expectResults([1219, 48, 50, 49, -3, 25.5, 1219 / 48])

    sheet().getRange('A3').setValue({ f: '=1/0' })
    await expectResults(['#DIV/0!', 47, 50, '#DIV/0!', '#DIV/0!', '#DIV/0!'])

    sheet().getRange('A3').setValue(1000)
    await expectResults([2216, 48, 50, 1000, -3, 26.5, 2216 / 48])
  }, 40_000)
})
