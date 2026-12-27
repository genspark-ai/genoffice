import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'

import { installDateFunctions } from '../src/renderer/date-functions'
import type { UniverRuntime } from '../src/renderer/univer-state'

const serial = (year: number, month: number, day: number): number =>
  Date.UTC(year, month - 1, day) / 86_400_000 + 25_569

const formulas: [formula: string, expected: number][] = [
  ['=EDATE(DATE(2026,1,31),1)', serial(2026, 2, 28)],
  ['=EDATE(DATE(2024,1,31),1)', serial(2024, 2, 29)],
  ['=EDATE(DATE(2024,2,29),12)', serial(2025, 2, 28)],
  ['=EDATE(DATE(2026,3,31),-1)', serial(2026, 2, 28)],
  ['=EDATE(DATE(2026,12,31),2)', serial(2027, 2, 28)],
  ['=EDATE(DATE(2026,1,15),1)', serial(2026, 2, 15)],
  ['=EDATE(DATE(2026,1,31),2)', serial(2026, 3, 31)],
  // 1 January, 31 January and 29 February 1900
  ['=EDATE(1,2)', 61],
  ['=EDATE(31,1)', 60],
  ['=EDATE(DATE(2026,3,15),-1.9)', serial(2026, 2, 15)],
  ['=EOMONTH(DATE(2026,3,15),-1.9)', serial(2026, 2, 28)],
  ['=EOMONTH(DATE(2026,1,31),1)', serial(2026, 2, 28)],
  // the end of the month for each of two dates, and for each of two months
  ['=SUM(EDATE({46053;46081},1))', serial(2026, 2, 28) + serial(2026, 3, 28)],
  ['=SUM(EDATE(DATE(2026,1,31),{1,3}))', serial(2026, 2, 28) + serial(2026, 4, 30)],
]

describe('date functions', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }
  const valueAt = (row: number) =>
    api.getActiveWorkbook()!.getActiveSheet().getSheet().getCellRaw(row, 0)

  beforeAll(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 40, columnCount: 5, cellData: {} } },
    })
    installed = installDateFunctions({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    formulas.forEach(([f], row) => sheet.getRange(row, 0, 1, 1).setValue({ f }))
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => {
    installed.dispose()
    univer.dispose()
  })

  it.each(formulas.map(([f, expected], row) => [f, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      expect(valueAt(row)?.v).toBe(expected)
    },
  )

  it.each([
    ['Asia/Shanghai', 7],
    ['America/New_York', 21],
  ])('takes the local date for TODAY in %s at %i:30', async (zone, hour) => {
    vi.stubEnv('TZ', zone)
    vi.useFakeTimers({ toFake: ['Date'], now: new Date(2026, 11, 25, hour, 30) })
    try {
      const sheet = api.getActiveWorkbook()!.getActiveSheet()
      sheet.getRange('A30:A31').setValues([[{ f: '=TODAY()' }], [{ f: '=TODAY()=INT(NOW())' }]])
      await new Promise((resolve) => setTimeout(resolve, 500))
      expect(new Date().getUTCHours()).not.toBe(hour)
      expect(valueAt(29)?.v).toBe(serial(2026, 12, 25))
      expect(valueAt(30)?.v).toBe(1)
    } finally {
      vi.useRealTimers()
      vi.unstubAllEnvs()
    }
  })
})
