import { CellValueType, LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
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
  // a time without a date is on 0 January 1900
  ['=DAY(TIME(8,0,0))*24+HOUR(TIME(8,0,0))', 8],
  ['=YEAR(0.99)+MONTH(0.99)', 1901],
  ['=DAY(1.5)', 1],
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

  it.each(['Asia/Shanghai', 'America/New_York'])(
    'takes a date that is a text in %s',
    async (zone) => {
      vi.stubEnv('TZ', zone)
      try {
        expect(new Date(2026, 0, 1).getTimezoneOffset()).not.toBe(0)
        const sheet = api.getActiveWorkbook()!.getActiveSheet()
        const texts = [
          '2026/1/1',
          '2026-01-01',
          '1/1/2026',
          'January 1, 2026',
          '2026/1/1 14:30',
          '46023',
        ]
        texts.forEach((v, row) => {
          sheet.getRange(row, 2).setValue({ v, t: CellValueType.STRING })
          const cell = `C${row + 1}`
          sheet.getRange(row, 3).setValue({
            f: `=YEAR(${cell})&"-"&MONTH(${cell})&"-"&DAY(${cell})&" "&EDATE(${cell},"1")`,
          })
        })
        sheet.getRange('D8').setValue({ f: '=SUM(YEAR(C1:C6))' })
        sheet.getRange('D9').setValue({ f: '=YEAR("soon")' })
        await new Promise((resolve) => setTimeout(resolve, 500))
        const read = (row: number) => sheet.getSheet().getCellRaw(row, 3)?.v
        expect(texts.map((_, row) => read(row))).toEqual(
          texts.map(() => `2026-1-1 ${serial(2026, 2, 1)}`),
        )
        expect([read(7), read(8)]).toEqual([6 * 2026, '#VALUE!'])
      } finally {
        vi.unstubAllEnvs()
      }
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
