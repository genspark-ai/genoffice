import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import {
  BaseFunction,
  IFunctionService,
  UniverFormulaEnginePlugin,
  type NumberValueObject,
} from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { installFailedFormulaFix } from '../src/renderer/failed-formula'
import type { UniverRuntime } from '../src/renderer/univer-state'

class Fails extends BaseFunction {
  override minParams = 0
  override maxParams = 1
  override calculate(): NumberValueObject {
    throw new Error('not today')
  }
}

class FailsLater extends Fails {
  override isAsync(): boolean {
    return true
  }
}

describe('a formula that fails', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }

  beforeEach(async () => {
    vi.spyOn(console, 'error').mockImplementation(() => {})
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 9, columnCount: 5, cellData: {} } },
    })
    installed = installFailedFormulaFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    univer
      .__getInjector()
      .get(IFunctionService)
      .registerExecutors(new Fails('FAILS'), new FailsLater('FAILSLATER'))
    api = FUniver.newAPI(univer)
  }, 30_000)

  afterEach(() => {
    installed.dispose()
    univer.dispose()
    vi.restoreAllMocks()
  })

  it.each([
    '=FAILS()',
    '=1+SUM(FAILS(A1),2)',
    '=FAILSLATER(A1)',
    // more digits than a text can have
    '=BASE(5,2,1E+15)',
    // two LETs with the same name
    '=LET(x,8,LET(x,2,x+x)*x)',
  ])('%s is #VALUE! and the others are calculated', async (formula) => {
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    const values = async (): Promise<unknown[]> => {
      await new Promise((resolve) => setTimeout(resolve, 500))
      return ['C1', 'C2', 'C3'].map((cell) => sheet.getRange(cell).getValue())
    }
    sheet.getRange('A1').setValue(1)
    sheet.getRange('C1').setValue({ f: '=A1*2' })
    sheet.getRange('C2').setValue({ f: formula })
    sheet.getRange('C3').setValue({ f: '=C1+1' })
    expect(await values()).toEqual([2, '#VALUE!', 3])

    // and they still are after the next edit
    sheet.getRange('A1').setValue(5)
    expect(await values()).toEqual([10, '#VALUE!', 11])
  })
})
