import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, describe, expect, it } from 'vitest'

import { installSortFix } from '../src/renderer/sort-function'
import type { UniverRuntime } from '../src/renderer/univer-state'

const settle = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

describe('SORT', () => {
  let univer: Univer
  let installed: { dispose(): void }

  /// B2:B4 is 30, 10, 20 and C2:C4 is 5, 8, 6. The formulas are in row 2, from E on.
  async function open(...formulas: string[]) {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 20, columnCount: 20, cellData: {} } },
    })
    installed = installSortFix({ univer } as unknown as UniverRuntime)
    await settle(0)
    const sheet = FUniver.newAPI(univer).getActiveWorkbook()!.getActiveSheet()
    const rows = [
      [30, 5],
      [10, 8],
      [20, 6],
    ]
    sheet.getRange('B2:C4').setValues(rows)
    formulas.forEach((f, at) => sheet.getRange(1, 4 + at).setValue({ f }))
    await settle(500)
    const column = (at: number) =>
      [1, 2, 3].map((row) => sheet.getRange(row, 4 + at).getCellData()?.v)
    return { sheet, column }
  }

  afterEach(() => {
    installed.dispose()
    univer.dispose()
  })

  it.each(['=SORT(B2:B4)', '=SORT(B2:B4,1,-1)', '=SUM(SORT(B2:B4))'])(
    'does not change what other formulas read after %s',
    async (sort) => {
      const { sheet, column } = await open(
        sort,
        '',
        '=SUMPRODUCT(B2:B4,C2:C4)',
        '=FILTER(C2:C4,B2:B4>15)',
      )
      expect(column(2)[0]).toBe(350)
      expect(column(3).slice(0, 2)).toEqual([5, 6])
      sheet.getRange('B3').setValue(12)
      await settle(500)
      expect(column(2)[0]).toBe(366)
      expect(column(3).slice(0, 2)).toEqual([5, 6])
    },
  )

  it('sorts as before', async () => {
    const { column } = await open('=SORT(B2:B4)', '=SORT(B2:B4,1,-1)', '=SORT(B2)')
    expect(column(0)).toEqual([10, 20, 30])
    expect(column(1)).toEqual([30, 20, 10])
    expect(column(2)[0]).toBe(30)
  })
})
