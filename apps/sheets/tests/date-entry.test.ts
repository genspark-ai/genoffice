import { CellValueType, numfmt } from '@univerjs/core'
import { afterEach, describe, expect, it } from 'vitest'

import { DEFAULT_SHORT_DATE, setSystemShortDate } from '@genoffice/xlsx-gateway/shared/short-date'

import {
  cellWithDayFirstDate,
  isDayFirstRegion,
  parseDayFirstDate,
} from '../src/renderer/date-entry'

afterEach(() => setSystemShortDate(DEFAULT_SHORT_DATE))

const ymd = (serial: number): readonly number[] => numfmt.dateFromSerial(serial).slice(0, 3)

describe('parseDayFirstDate', () => {
  it('reads full dates day-first with the region-ordered pattern', () => {
    expect(parseDayFirstDate('10/12/2026')).toEqual({ v: 46366, z: 'dd/mm/yyyy' })
    expect(parseDayFirstDate('20/12/2026')).toEqual({ v: 46376, z: 'dd/mm/yyyy' })
    expect(parseDayFirstDate('10/12/26')).toEqual({ v: 46366, z: 'dd/mm/yy' })
    expect(parseDayFirstDate('10-12-2026')).toEqual({ v: 46366, z: 'dd-mm-yyyy' })
    expect(parseDayFirstDate('10.12.2026')).toEqual({ v: 46366, z: 'dd.mm.yyyy' })
  })

  it('keeps the time half of a date-time', () => {
    const parsed = parseDayFirstDate('10/12/2026 14:30')
    expect(parsed?.z).toBe('dd/mm/yyyy hh:mm')
    expect(Math.floor(parsed?.v ?? 0)).toBe(46366)
  })

  it('reads day/month without a year day-first, mirroring the pattern', () => {
    // numfmt itself only flips dated forms with a year, so these are swapped
    const dec10 = parseDayFirstDate('10/12')
    expect(dec10?.z).toBe('dd/mm')
    expect(ymd(dec10?.v ?? 0).slice(1)).toEqual([12, 10])
    const jan31 = parseDayFirstDate('31/1')
    expect(jan31?.z).toBe('d/m')
    expect(ymd(jan31?.v ?? 0).slice(1)).toEqual([1, 31])
    const feb1 = parseDayFirstDate('1/2')
    expect(feb1?.z).toBe('d/m')
    expect(ymd(feb1?.v ?? 0).slice(1)).toEqual([2, 1])
    const apr5 = parseDayFirstDate('5-4')
    expect(apr5?.z).toBe('d-m')
    expect(ymd(apr5?.v ?? 0).slice(1)).toEqual([4, 5])
  })

  it('the emitted pattern reads back exactly what was typed', () => {
    for (const text of ['20/12/2026', '10/12/2026', '31/1', '10/12', '10.12.2026']) {
      const parsed = parseDayFirstDate(text)
      expect(parsed && numfmt.format(parsed.z, parsed.v)).toBe(text)
    }
  })

  it('leaves order-insensitive and non-date text to the builtin parser', () => {
    expect(parseDayFirstDate('2026-12-10')).toBeNull()
    expect(parseDayFirstDate('12/20/2026')).toBeNull()
    expect(parseDayFirstDate('13/13/2026')).toBeNull()
    expect(parseDayFirstDate('12/2026')).toBeNull()
    expect(parseDayFirstDate('5')).toBeNull()
    expect(parseDayFirstDate('5.4')).toBeNull()
    expect(parseDayFirstDate('1,234.5')).toBeNull()
    expect(parseDayFirstDate('')).toBeNull()
    expect(parseDayFirstDate('abc')).toBeNull()
  })
})

describe('cellWithDayFirstDate', () => {
  const enter = (): void => setSystemShortDate('dd/mm/yyyy')

  it('is region-gated by the system short date', () => {
    expect(isDayFirstRegion()).toBe(false)
    const cell = { v: '20/12/2026' }
    expect(cellWithDayFirstDate(cell, undefined)).toBe(cell)
    enter()
    expect(isDayFirstRegion()).toBe(true)
  })

  it('commits typed dates as serials with the day-first pattern', () => {
    enter()
    expect(cellWithDayFirstDate({ v: '20/12/2026' }, undefined)).toEqual({
      v: 46376,
      t: CellValueType.NUMBER,
      s: { n: { pattern: 'dd/mm/yyyy' } },
    })
    // the pattern merges into an existing inline style object
    expect(cellWithDayFirstDate({ v: '10/12/2026', s: { bl: 1 } }, undefined)).toEqual({
      v: 46366,
      t: CellValueType.NUMBER,
      s: { bl: 1, n: { pattern: 'dd/mm/yyyy' } },
    })
  })

  it('keeps an existing date format, fixing only the value', () => {
    enter()
    expect(cellWithDayFirstDate({ v: '10/12/2026', s: 'style-id' }, 'd/m/yyyy')).toEqual({
      v: 46366,
      t: CellValueType.NUMBER,
      s: 'style-id',
    })
  })

  it('still sets the date pattern over a non-date format', () => {
    enter()
    expect(cellWithDayFirstDate({ v: '20/12/2026' }, '#,##0.00')).toEqual({
      v: 46376,
      t: CellValueType.NUMBER,
      s: { n: { pattern: 'dd/mm/yyyy' } },
    })
  })

  it('round-trips an existing date cell reopened in the editor', () => {
    enter()
    // BEFORE_CELL_EDIT hands the editor the display text; committing it
    // unchanged must land on the same serial, not a swapped date
    const committed = cellWithDayFirstDate({ v: '10/12/2026' }, 'dd/mm/yyyy')
    expect(committed).toEqual({ v: 46366, t: CellValueType.NUMBER })
  })

  it('leaves text cells, formulas, rich text and plain numbers alone', () => {
    enter()
    for (const kept of [
      { v: '20/12/2026', t: CellValueType.STRING },
      { v: '20/12/2026', t: CellValueType.FORCE_STRING },
      { v: '20/12/2026', f: '=A1' },
      { v: '20/12/2026', p: { body: { dataStream: '20/12/2026\r\n' } } },
      { v: '5.47' },
      { v: 46376 },
      { v: 'hello' },
    ])
      expect(cellWithDayFirstDate(kept as never, undefined)).toBe(kept)
    const textFormatted = { v: '20/12/2026' }
    expect(cellWithDayFirstDate(textFormatted, '@')).toBe(textFormatted)
  })
})
