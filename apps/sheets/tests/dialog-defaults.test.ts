import { describe, expect, it } from 'vitest'

import { searchFunctions, type FunctionSpec } from '../src/renderer/function-catalog'
import type { PivotField } from '../src/renderer/pivot-field-model'
import { pivotTargetCell } from '../src/renderer/pivot-target'
import { firstSortColumn, sortColumnLabel } from '../src/renderer/sort-columns'
import { defaultSubtotalColumn } from '../src/renderer/subtotal-column'

const fn = (name: string, abstract = ''): FunctionSpec => ({
  name,
  category: 'Math',
  syntax: `${name}()`,
  abstract,
  description: abstract,
  params: [],
})

describe('searchFunctions', () => {
  const catalog = [
    fn('ACCRINT', 'Interest of a security'),
    fn('DSUM', 'Adds numbers'),
    fn('IMSUM', 'Adds complex numbers'),
    fn('SUBTOTAL'),
    fn('SUMIF'),
    fn('SUM'),
    fn('AVERAGE', 'Mean of the sum'),
    fn('ABS', 'Absolute value'),
  ]
  const names = (query: string): string[] => searchFunctions(catalog, query).map((s) => s.name)

  it('puts the exact name first, then starts, contains and description matches', () => {
    expect(names('sum')).toEqual(['SUM', 'SUMIF', 'DSUM', 'IMSUM', 'AVERAGE'])
  })

  it('sorts by name within a group', () => {
    expect(names(' SU ')).toEqual(['SUBTOTAL', 'SUM', 'SUMIF', 'DSUM', 'IMSUM', 'AVERAGE'])
  })

  it('finds nothing for an unknown text and everything for an empty one', () => {
    expect(names('zzz')).toEqual([])
    expect(names(' ')).toHaveLength(catalog.length)
  })
})

describe('sortColumnLabel', () => {
  const region = { label: 'Column A', header: 'Region', colIndex: 0 }

  it('shows the header only while the list has headers', () => {
    expect(sortColumnLabel(region, true)).toBe('Region')
    expect(sortColumnLabel(region, false)).toBe('Column A')
  })

  it('falls back to the letter for an empty header cell', () => {
    expect(sortColumnLabel({ ...region, header: '' }, true)).toBe('Column A')
  })
})

describe('firstSortColumn', () => {
  const columns = ['A', 'B', 'C'].map((letter, colIndex) => ({
    label: `Column ${letter}`,
    header: '',
    colIndex: colIndex + 3,
  }))

  it('starts on the first column of the selection', () => {
    expect(firstSortColumn(columns, null)).toBe(3)
  })

  it('starts on the column the selection had before it grew', () => {
    expect(firstSortColumn(columns, 4)).toBe(4)
    expect(firstSortColumn(columns, 5)).toBe(5)
  })

  it('falls back to the first column for one the list does not have', () => {
    expect(firstSortColumn(columns, 30)).toBe(3)
    expect(firstSortColumn(columns, 0)).toBe(3)
  })

  it('accepts an empty list', () => {
    expect(firstSortColumn([], 4)).toBeNull()
  })
})

describe('defaultSubtotalColumn', () => {
  const fields = (...numeric: boolean[]): PivotField[] =>
    numeric.map((flag, index) => ({ label: `F${index}`, colIndex: index + 2, numeric: flag }))

  it('takes the last numeric column', () => {
    expect(defaultSubtotalColumn(fields(false, true, true, false))).toBe(4)
  })

  it('takes the last column when none is numeric', () => {
    expect(defaultSubtotalColumn(fields(false, false, false))).toBe(4)
  })

  it('leaves the first column to the grouping unless it is the only one', () => {
    expect(defaultSubtotalColumn(fields(true, false, false))).toBe(4)
    expect(defaultSubtotalColumn(fields(true))).toBe(2)
  })

  it('accepts an empty list', () => {
    expect(defaultSubtotalColumn([])).toBe(0)
  })
})

describe('pivotTargetCell', () => {
  it('accepts one cell of the sheet', () => {
    expect(pivotTargetCell(' f1 ')).toBe('F1')
    expect(pivotTargetCell('$G$3')).toBe('$G$3')
    expect(pivotTargetCell('XFD1048576')).toBe('XFD1048576')
  })

  it('refuses empty text, ranges, names and cells outside the sheet', () => {
    for (const text of ['', '  ', 'A', '1', 'A0', 'A1:B2', 'Sheet2!A1', 'XFE1', 'A1048577']) {
      expect(pivotTargetCell(text)).toBeNull()
    }
  })
})
