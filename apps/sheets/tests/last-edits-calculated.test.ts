import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import { lastEditsCalculated } from '../src/renderer/formula-settle'
import {
  installFormulaStreamHold,
  noteFormulaStreamChunk,
} from '../src/renderer/formula-stream-hold'
import type { UniverRuntime } from '../src/renderer/univer-state'

describe('lastEditsCalculated', () => {
  let univer: Univer
  let api: FUniver
  const sheet = () => api.getActiveWorkbook()!.getActiveSheet()
  const runtime = () => ({ univer }) as unknown as UniverRuntime
  const wait = () => lastEditsCalculated(runtime())

  /** 2 in A1, and =A1*3 in B1 */
  beforeEach(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: {
        s1: { id: 's1', name: 'Data', cellData: { 0: { 0: { v: 2 }, 1: { f: '=A1*3' } } } },
      },
    })
    api = FUniver.newAPI(univer)
    await wait()
  }, 20_000)

  afterEach(() => univer.dispose())

  it('waits for the results of an edit', async () => {
    sheet().getRange('A1').setValue(50)
    await wait()
    expect(sheet().getSheet().getCellRaw(0, 1)?.v).toBe(150)
  })

  it('waits for the last of several edits', async () => {
    sheet().getRange('A1').setValue(50)
    await new Promise((resolve) => setTimeout(resolve, 110))
    sheet().getRange('A1').setValue(60)
    await wait()
    expect(sheet().getSheet().getCellRaw(0, 1)?.v).toBe(180)
  })

  it('waits for a calculation that is held back while cells are loaded', async () => {
    installFormulaStreamHold(runtime())
    noteFormulaStreamChunk()
    sheet().getRange('A1').setValue(70)
    await wait()
    expect(sheet().getSheet().getCellRaw(0, 1)?.v).toBe(210)
  })

  it('returns soon if there is nothing to calculate', async () => {
    const start = Date.now()
    await wait()
    expect(Date.now() - start).toBeLessThan(2_000)
  })
})
