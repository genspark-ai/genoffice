import { describe, expect, it } from 'vitest'
import { BooleanNumber, CellValueType } from '@univerjs/core'
import {
  compareDisplayKey,
  compareRangeMatrices,
  compareRowKey,
  compareVisibility,
} from '../src/renderer/compare-ranges'

const cell = (v: string | number | boolean | null) => (v === null ? null : ({ v } as never))

describe('data comparison display keys (#3556)', () => {
  it('folds numbers, text and booleans like Excel duplicateValues', () => {
    expect(compareDisplayKey(cell(1981233))).toBe(compareDisplayKey(cell('1981233')))
    expect(compareDisplayKey(cell(0.1 + 0.2))).toBe('0.3')
    expect(compareDisplayKey(cell(' abc '))).toBe('ABC')
    expect(compareDisplayKey(cell('abc'), true)).toBe('abc')
    expect(compareDisplayKey({ v: 1, t: CellValueType.BOOLEAN } as never)).toBe('TRUE')
    expect(compareDisplayKey({ v: BooleanNumber.FALSE, t: CellValueType.BOOLEAN } as never)).toBe(
      'FALSE',
    )
    expect(compareDisplayKey(cell(''), true)).toBeNull()
    expect(compareDisplayKey({ v: null, p: { body: { dataStream: 'hello\r\n' } } } as never)).toBe(
      'HELLO',
    )
  })

  it('compares whole rows and skips blank rows', () => {
    const a = [
      [cell('A'), cell(1)],
      [cell(null), cell(null)],
      [cell('B'), cell(2)],
    ]
    const b = [
      [cell('a'), cell('1')],
      [cell('C'), cell(3)],
    ]
    const out = compareRangeMatrices(a, b)
    expect(out.commonA).toEqual([0])
    expect(out.onlyInA).toEqual([2])
    expect(out.onlyInB).toEqual([1])
    expect([...out.keysA]).toEqual(['A\u00001', 'B\u00002'])
    expect(compareRowKey([cell(null), cell('')])).toBeNull()
  })

  it('honours case sensitivity and header rows', () => {
    const a = [[cell('ID')], [cell('abc')], [cell('DEF')]]
    const b = [[cell('ID')], [cell('ABC')], [cell('XYZ')]]
    const insensitive = compareRangeMatrices(a, b, { skipRows: 1 })
    expect(insensitive.commonA).toEqual([1])
    expect(insensitive.onlyInA).toEqual([2])
    const sensitive = compareRangeMatrices(a, b, { skipRows: 1, caseSensitive: true })
    expect(sensitive.onlyInA).toEqual([1, 2])
    expect(sensitive.commonA).toEqual([])
    expect(sensitive.onlyInB).toEqual([1, 2])
  })

  it('filters exact rows when the first column repeats with different values (#3570)', () => {
    // A = (1, Alice), (1, Bob); B = (1, Alice) — a first-column whitelist of {1}
    // would wrongly keep Alice as a difference too.
    const a = [
      [cell(1), cell('Alice')],
      [cell(1), cell('Bob')],
    ]
    const b = [[cell(1), cell('Alice')]]
    const cmp = compareRangeMatrices(a, b)
    expect(cmp.onlyInA).toEqual([1])
    expect(cmp.commonA).toEqual([0])
    const spans = { sheetId: 's1', startRow: 0, rows: a.length }
    const bSpan = { sheetId: 's1', startRow: 0, rows: b.length }
    expect(compareVisibility(spans, bSpan, cmp, 'filterDiff')).toMatchObject({
      hideA: [0],
      showA: [1],
    })
    expect(compareVisibility(spans, bSpan, cmp, 'filterCommon')).toMatchObject({
      hideA: [1],
      showA: [0],
    })
  })

  it('does not keep cross-product rows when first-column values are swapped', () => {
    const a = [
      [cell(1), cell('Alice')],
      [cell(2), cell('Bob')],
      [cell(3), cell('Carol')],
    ]
    const b = [
      [cell(1), cell('Bob')],
      [cell(2), cell('Alice')],
    ]
    const cmp = compareRangeMatrices(a, b)
    expect(cmp.commonA).toEqual([])
    expect(cmp.commonB).toEqual([])
    expect(
      compareVisibility(
        { sheetId: 's1', startRow: 0, rows: a.length },
        { sheetId: 's1', startRow: 0, rows: b.length },
        cmp,
        'filterCommon',
      ),
    ).toMatchObject({ hideA: [0, 1, 2], hideB: [0, 1] })
  })

  it('keeps shared rows unambiguous for side-by-side ranges', () => {
    const a = [
      [cell(1), cell('Alice')],
      [cell(2), cell('Bob')],
    ]
    const b = [
      [cell(1), cell('Alice')],
      [cell(9), cell('Zoe')],
    ]
    // Same rows, different columns: offsets map onto the same physical rows
    const cmp = compareRangeMatrices(a, b)
    expect(
      compareVisibility(
        { sheetId: 's1', startRow: 0, rows: 2 },
        { sheetId: 's1', startRow: 0, rows: 2 },
        cmp,
        'filterDiff',
      ),
    ).toMatchObject({ hideA: [0], hideB: [0] })
    expect(
      compareVisibility(
        { sheetId: 's1', startRow: 0, rows: 2 },
        { sheetId: 's1', startRow: 0, rows: 2 },
        cmp,
        'filterCommon',
      ),
    ).toMatchObject({ hideA: [1], hideB: [1] })
  })

  it('keeps sheets separate and preserves header rows (#3570 cross-sheet)', () => {
    // Sheet A: header, Alice, Bob; Sheet B: header, Carol, Alice
    const a = [[cell('Name')], [cell('Alice')], [cell('Bob')]]
    const b = [[cell('Name')], [cell('Carol')], [cell('Alice')]]
    const cmp = compareRangeMatrices(a, b, { skipRows: 1 })
    expect(cmp.onlyInA).toEqual([2])
    expect(cmp.commonA).toEqual([1])
    expect(cmp.onlyInB).toEqual([1])
    expect(cmp.commonB).toEqual([2])
    const spanA = { sheetId: 'sheetA', startRow: 0, rows: a.length, skipRows: 1 }
    const spanB = { sheetId: 'sheetB', startRow: 0, rows: b.length, skipRows: 1 }
    // Differences: show Bob on A and Carol on B; Alice hidden on both; headers kept
    expect(compareVisibility(spanA, spanB, cmp, 'filterDiff')).toMatchObject({
      hideA: [1],
      showA: [2],
      hideB: [2],
      showB: [1],
    })
    // Common: show Alice on both; Bob and Carol hidden; headers kept
    expect(compareVisibility(spanA, spanB, cmp, 'filterCommon')).toMatchObject({
      hideA: [2],
      showA: [1],
      hideB: [1],
      showB: [2],
    })
  })
})
