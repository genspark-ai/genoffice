import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { installFullCacheKeys } from '../src/renderer/formula-cache-keys'

describe('two formulas whose keys have the same hash', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }
  const sheet = () => api.getActiveWorkbook()!.getActiveSheet()
  const cell = (a1: string) => {
    const range = sheet().getRange(a1)
    return sheet().getSheet().getCellRaw(range.getRow(), range.getColumn())
  }

  const open = (id: string) =>
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id,
      sheetOrder: ['rId1'],
      sheets: { rId1: { id: 'rId1', name: 'Data', rowCount: 12_000 } },
    })

  beforeEach(() => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    installed = installFullCacheKeys()
    api = FUniver.newAPI(univer)
  })

  afterEach(() => {
    installed.dispose()
    univer.dispose()
  })

  it('keep their results and their text', async () => {
    open('wb')
    // One formula, filled down. These two rows have the same hash.
    const formula = (row: number) =>
      `=IF(C${row}>B${row},"over budget",IF(C${row}>B${row}*0.9,"close to the limit","within budget"))`
    sheet()
      .getRange('B9552:D9552')
      .setValues([[{ v: 100 }, { v: 50 }, { f: formula(9552) }]])
    sheet()
      .getRange('B11310:D11310')
      .setValues([[{ v: 100 }, { v: 200 }, { f: formula(11310) }]])
    await vi.waitFor(() => expect(cell('D9552')?.v).toBe('within budget'), 10_000)
    expect(cell('D11310')?.v).toBe('over budget')

    sheet().insertRowsBefore(0, 1)
    expect(cell('D9553')?.f).toBe(formula(9553))
    expect(cell('D11311')?.f).toBe(formula(11311))
  }, 20_000)

  it.each([
    ['its range', '588d57eb448a0a4294fd01bc20c8126a57eee3f8d7de781feb792374a453e63e', 52, 1158],
    ['its formula', '88611084c142c89f4f684352a311cb38bc11a034aaeed8ad6a472e3d8d73f262', 79, 2873],
  ])(
    'keep their results if %s and the id of the file make the hash',
    async (_what, sha, a, b) => {
      open(`file-${sha}`)
      for (const [row, value] of [
        [a, 1],
        [b, 2],
      ] as const) {
        sheet()
          .getRange(`B${row}:D${row}`)
          .setValues([[value, value, value]])
      }
      sheet()
        .getRange('F1:F2')
        .setValues([[{ f: `=SUM(B${a}:D${a})` }], [{ f: `=SUM(B${b}:D${b})` }]])
      await vi.waitFor(() => expect(cell('F1')?.v).toBe(3), 10_000)
      expect(cell('F2')?.v).toBe(6)
    },
    20_000,
  )
})
