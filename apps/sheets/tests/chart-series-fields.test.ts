import { describe, expect, it } from 'vitest'

import {
  editedSeriesRef,
  pickedSeriesRef,
  readSeriesRef,
  SeriesRefError,
} from '../src/renderer/chart-series-fields'

describe('editedSeriesRef', () => {
  const current = "'Data'!$B$2:$B$7"

  it('reads nothing while the field still shows the current reference', () => {
    expect(editedSeriesRef(current, current)).toBeNull()
    expect(editedSeriesRef(`  =${current} `, current)).toBeNull()
    expect(editedSeriesRef("'data'!b2:b7", current)).toBeNull()
  })

  it('reads nothing for a blank field', () => {
    expect(editedSeriesRef('   ', current)).toBeNull()
    expect(editedSeriesRef('=', undefined)).toBeNull()
  })

  it('returns the typed reference when it differs', () => {
    expect(editedSeriesRef("'Data'!$B$2:$B$8", current)).toBe("'Data'!$B$2:$B$8")
    expect(editedSeriesRef('=C2:C7', current)).toBe('C2:C7')
    expect(editedSeriesRef('Other!B2:B7', current)).toBe('Other!B2:B7')
    expect(editedSeriesRef('B2:B7', undefined)).toBe('B2:B7')
  })

  it('keeps an unchanged multi-area reference untouched', () => {
    const areas = "('Data'!$B$2:$B$4,'Data'!$B$6:$B$8)"
    expect(editedSeriesRef(areas, areas)).toBeNull()
  })
})

describe('pickedSeriesRef', () => {
  it('spells a grid pick as an absolute sheet-qualified range', () => {
    expect(
      pickedSeriesRef({ startRow: 3, endRow: 9, startColumn: 3, endColumn: 3 }, 'Sheet 2'),
    ).toBe("'Sheet 2'!$D$4:$D$10")
  })

  it('doubles apostrophes in the sheet name', () => {
    expect(
      pickedSeriesRef({ startRow: 0, endRow: 0, startColumn: 26, endColumn: 27 }, "Q1's"),
    ).toBe("'Q1''s'!$AA$1:$AB$1")
  })

  it('takes no row-header, column-header or select-all pick', () => {
    const band = { startRow: 0, endRow: 999, startColumn: 2, endColumn: 2 }
    expect(pickedSeriesRef({ ...band, rangeType: 2 }, 'Data')).toBeNull()
    expect(pickedSeriesRef({ ...band, rangeType: 1 }, 'Data')).toBeNull()
    expect(pickedSeriesRef({ ...band, rangeType: 3 }, 'Data')).toBeNull()
    expect(pickedSeriesRef({ ...band, rangeType: 0 }, 'Data')).toBe("'Data'!$C$1:$C$1000")
  })

  it('round-trips through editedSeriesRef as unchanged', () => {
    const ref = pickedSeriesRef({ startRow: 1, endRow: 6, startColumn: 1, endColumn: 1 }, 'Data')
    expect(editedSeriesRef(ref ?? '', "'Data'!$B$2:$B$7")).toBeNull()
  })
})

describe('readSeriesRef', () => {
  it('words an address the parser refuses', async () => {
    const read = () => Promise.reject(new Error('Invalid cell address: ZZ'))
    await expect(readSeriesRef(read, 0, 'values', 'fallback')).rejects.toThrow('fallback')
  })

  it('passes a successful read through', async () => {
    await expect(readSeriesRef(async () => 7, 0, 'values', 'fallback')).resolves.toBe(7)
  })

  it('tags a failed read with its row and field', async () => {
    const failure = readSeriesRef(
      async () => {
        throw new Error('Range must be one row or column.')
      },
      2,
      'categories',
      'fallback',
    )
    await expect(failure).rejects.toBeInstanceOf(SeriesRefError)
    await expect(failure).rejects.toMatchObject({
      message: 'Range must be one row or column.',
      row: 2,
      field: 'categories',
    })
  })

  it('uses the fallback message for a non-Error rejection', async () => {
    await expect(
      readSeriesRef(() => Promise.reject('nope'), 1, 'values', 'fallback'),
    ).rejects.toMatchObject({ message: 'fallback', row: 1, field: 'values' })
  })
})
