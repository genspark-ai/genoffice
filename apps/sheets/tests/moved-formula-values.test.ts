import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { installMovedFormulaValues } from '../src/renderer/moved-formula-values'
import type { UniverRuntime } from '../src/renderer/univer-state'

describe('formulas of a sheet in which rows are moved', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }
  const sheet = () => api.getActiveWorkbook()!.getActiveSheet()
  const cells = (...addresses: string[]) =>
    addresses.map((a1) => {
      const range = sheet().getRange(a1)
      return sheet().getSheet().getCellRaw(range.getRow(), range.getColumn())?.v
    })

  /** 1 to 4 in column A, the double of each in B, and the sum of A in C1 */
  beforeEach(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    const cellData = Object.fromEntries(
      [1, 2, 3, 4].map((n) => [n - 1, { 0: { v: n }, 1: { f: `=A${n}*2`, v: n * 2 } }]),
    )
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: {
        s1: {
          id: 's1',
          name: 'Data',
          cellData: { ...cellData, 0: { ...cellData[0], 2: { f: '=SUM(A1:A4)', v: 10 } } },
        },
      },
    })
    installed = installMovedFormulaValues({ univer } as unknown as UniverRuntime)
    api = FUniver.newAPI(univer)
    await new Promise((resolve) => setTimeout(resolve, 300))
  }, 20_000)

  afterEach(() => {
    installed.dispose()
    univer.dispose()
  })

  it('keep their values while a row is inserted', async () => {
    sheet().insertRowsBefore(2, 1)
    expect(cells('B1', 'B2', 'B3', 'B4', 'B5', 'C1')).toEqual([2, 4, undefined, 6, 8, 10])
    sheet().getRange('A3').setValue(100)
    await vi.waitFor(() => expect(cells('C1')).toEqual([110]), 10_000)
  }, 20_000)

  it('keep them until the calculation when a row is deleted', async () => {
    sheet().deleteRows(3, 1)
    expect(cells('B1', 'B2', 'B3', 'B4', 'C1')).toEqual([2, 4, 6, undefined, 10])
    await vi.waitFor(() => expect(cells('C1')).toEqual([6]), 10_000)
  }, 20_000)

  it('are empty until the calculation if they are new', async () => {
    sheet().getRange('C2').setValue(5)
    sheet().getRange('C2').setValue({ f: '=A1+7' })
    expect(cells('C2')).toEqual([undefined])
    await vi.waitFor(() => expect(cells('C2')).toEqual([8]), 10_000)
  }, 20_000)
})
