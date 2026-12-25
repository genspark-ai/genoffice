import { LocaleType, LogLevel, Univer, UniverInstanceType, type ICellData } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, describe, expect, it } from 'vitest'

import { createEditJournal, recordSetRangeValues } from '../src/renderer/edit-journal'
import { installFormulaKeepOnFormat } from '../src/renderer/formula-keep-on-format'
import type { UniverRuntime } from '../src/renderer/univer-state'
import { applyJournalOverlay } from '../src/renderer/univer-sync'

let univer: Univer | null = null
afterEach(() => {
  univer?.dispose()
  univer = null
})

const settled = () => new Promise((resolve) => setTimeout(resolve, 400))

/** A1 is 5, B1 is A1*2. */
async function open() {
  univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        name: 'Data',
        rowCount: 20,
        columnCount: 10,
        cellData: { 0: { 0: { v: 5, t: 2 }, 1: { f: '=A1*2', v: 10, t: 2 } } },
      },
    },
  })
  installFormulaKeepOnFormat({ univer } as unknown as UniverRuntime)
  await settled()
  const sheet = FUniver.newAPI(univer).getActiveWorkbook()!.getActiveSheet()
  return {
    sheet,
    write: (cell: unknown) => sheet.getRange('B1').setValue(cell as ICellData),
    /** B1 after A1 has become 7. */
    async result() {
      await settled()
      sheet.getRange('A1').setValue(7)
      await settled()
      const cell = sheet.getSheet().getCellRaw(0, 1)
      return { f: cell?.f, v: cell?.v }
    },
  }
}

const calculated = { f: '=A1*2', v: 14 }

describe('a formula cell', () => {
  it.each([
    ['is indented', { s: { pd: { l: 9 } } }],
    ['loses its format', { s: null }],
    ['gets locked', { custom: { locked: true } }],
  ])('goes on calculating when it %s', async (_what, cell) => {
    const { write, result } = await open()
    write(cell)
    expect(await result()).toEqual(calculated)
  })

  it('gets the new format', async () => {
    const { sheet, write } = await open()
    write({ s: { va: 3 } })
    expect(sheet.getRange('B1').getCellStyleData()?.va).toBe(3)
  })

  it.each([
    ['a number', { v: 3 }, 3],
    ['a number and a format', { v: 3, s: { bl: 1 } }, 3],
    ['nothing', { v: null, f: null, si: null }, undefined],
  ])('is no formula any more when %s is written', async (_what, cell, v) => {
    const { write, result } = await open()
    write(cell)
    expect(await result()).toEqual({ f: undefined, v })
  })

  it.each([
    ['was made bold', { s: { bl: 1 } }],
    ['was typed over, which was undone', { f: '=A1*2', v: 10, t: 2, s: null, p: null }],
  ])('goes on calculating when it %s and is loaded again', async (_what, cell) => {
    const { sheet, result } = await open()
    const journal = createEditJournal()
    recordSetRangeValues(journal, 's1', { 0: { 1: cell } })
    const area = { startRow: 0, endRow: 9, startColumn: 0, endColumn: 9 }
    applyJournalOverlay(sheet, journal, area)
    expect(await result()).toEqual(calculated)
  })
})
