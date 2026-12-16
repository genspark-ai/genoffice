import { CellValueType, ObjectMatrix, Styles } from '@univerjs/core'
import {
  FORMULA_REF_TO_ARRAY_CACHE,
  RangeReferenceObject,
  type ArrayValueObject,
} from '@univerjs/engine-formula'
import { afterEach, describe, expect, it } from 'vitest'

import {
  CACHED_RANGE_CELLS_MAX,
  installReferenceReadFastPath,
} from '../src/renderer/reference-read-fast-path'

const UNIT = 'book'
const SHEET = 'sheet'

type CellLike = Record<string, unknown>

/** a sheet with numbers (styled and not), text, booleans, errors, blanks and array-formula cells */
function sheetCells(): Record<number, Record<number, CellLike>> {
  return {
    0: {
      0: { v: 5, t: CellValueType.NUMBER, s: 'pct' },
      1: { v: 'text', t: CellValueType.STRING },
      2: { v: 1, t: CellValueType.BOOLEAN },
    },
    1: {
      // under the runtime value 42: a range starting here takes its format
      0: { v: 2.5, t: CellValueType.NUMBER, s: 'pct' },
      1: { v: '#DIV/0!', t: CellValueType.STRING },
      2: { v: '', t: CellValueType.STRING },
    },
    2: {
      0: { v: 7, t: CellValueType.NUMBER, s: 'txt' },
      1: { v: 3, t: CellValueType.NUMBER, s: 'pct' },
      // a cell the array formula at C3 spills into
      2: { f: '=SEQUENCE(2)', v: 1, t: CellValueType.NUMBER },
    },
    3: {
      // C4's value lives only in the array formula's cells
      0: { v: 8, t: CellValueType.NUMBER, s: { n: { pattern: '0.0' } } },
    },
    5: { 1: { v: 9, t: CellValueType.NUMBER } },
  }
}

function reference(range: {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}): RangeReferenceObject {
  const ref = new RangeReferenceObject(range, SHEET, UNIT)
  ref.setDefaultUnitId(UNIT)
  ref.setDefaultSheetId(SHEET)
  ref.setUnitData({
    [UNIT]: {
      [SHEET]: {
        cellData: new ObjectMatrix(sheetCells() as never),
        rowCount: 100,
        columnCount: 20,
      },
    },
  } as never)
  ref.setUnitStylesData({
    [UNIT]: new Styles({ pct: { n: { pattern: '0%' } }, txt: { n: { pattern: '@' } } }),
  } as never)
  ref.setRuntimeData({
    [UNIT]: { [SHEET]: new ObjectMatrix({ 1: { 0: { v: 42, t: CellValueType.NUMBER } } }) },
  } as never)
  ref.setArrayFormulaCellData({
    [UNIT]: { [SHEET]: new ObjectMatrix({ 3: { 2: { v: 2, t: CellValueType.NUMBER } } }) },
  } as never)
  ref.setArrayFormulaRange({
    [UNIT]: {
      [SHEET]: { 2: { 2: { startRow: 2, endRow: 3, startColumn: 2, endColumn: 2 } } },
    },
  } as never)
  ref.setRuntimeArrayFormulaCellData({} as never)
  ref.setRuntimeArrayFormulaRange({} as never)
  ref.setRuntimeFeatureCellData({
    feature: { [UNIT]: { [SHEET]: new ObjectMatrix({ 4: { 1: { v: 'f', t: 1 } } }) } },
  } as never)
  return ref
}

/** what each slot of a range's array holds: its kind, value and number format */
function describeArray(array: unknown): unknown {
  const value = array as ArrayValueObject
  return {
    rows: value.getRowCount(),
    columns: value.getColumnCount(),
    cells: value.getArrayValue().map((row) =>
      row.map((cell) => {
        const object = cell as unknown as {
          constructor: { name: string }
          getValue(): unknown
          getPattern?(): string
          isNull(): boolean
        }
        return [
          object.isNull() ? 'null' : object.constructor.name,
          object.getValue(),
          object.getPattern?.() ?? '',
        ]
      }),
    ),
  }
}

const RANGES = [
  { startRow: 0, endRow: 5, startColumn: 0, endColumn: 2 },
  { startRow: 2, endRow: 4, startColumn: 1, endColumn: 2 },
  { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
  { startRow: 3, endRow: 3, startColumn: 0, endColumn: 0 },
  { startRow: 1, endRow: 2, startColumn: 0, endColumn: 0 },
]

let installed: { dispose(): void } | null = null
afterEach(() => {
  installed?.dispose()
  installed = null
  FORMULA_REF_TO_ARRAY_CACHE.clear()
})

describe('installReferenceReadFastPath', () => {
  it('builds the same arrays as Univer', () => {
    const stock = RANGES.map((range) => describeArray(reference(range).toArrayValueObject(false)))
    installed = installReferenceReadFastPath()
    const fast = RANGES.map((range) => describeArray(reference(range).toArrayValueObject(false)))
    expect(fast).toEqual(stock)
    // the stock array has a first cell formatted 0%, a text-format number and the runtime value
    expect(JSON.stringify(stock[0])).toContain('"0%"')
    expect(JSON.stringify(stock[0])).toContain('42')
    // a range starting on the runtime value formats it with the sheet cell's 0%
    expect(JSON.stringify(stock[4])).toContain('["NumberValueObject",42,"0%"]')
    // C4 comes from the array formula
    expect(JSON.stringify(stock[1])).toContain('["NumberValueObject",2,""]')
  })

  it('answers repeated reads from the cache', () => {
    installed = installReferenceReadFastPath()
    const range = RANGES[0]!
    const first = reference(range).toArrayValueObject()
    expect(reference(range).toArrayValueObject()).toBe(first)
    expect(reference(range).toArrayValueObject(false)).not.toBe(first)
  })

  it('keeps the cached ranges under the cell budget, newest first', () => {
    installed = installReferenceReadFastPath()
    const rowsEach = CACHED_RANGE_CELLS_MAX / 4
    const ranges = [0, 1, 2, 3, 4].map((column) => ({
      startRow: 0,
      endRow: rowsEach - 1,
      startColumn: column,
      endColumn: column,
    }))
    const arrays = ranges.map((range) => reference(range).toArrayValueObject())
    // the fifth range pushed the first out; the other four are still cached
    expect(reference(ranges[0]!).toArrayValueObject()).not.toBe(arrays[0])
    expect(reference(ranges[4]!).toArrayValueObject()).toBe(arrays[4])
    expect(reference(ranges[2]!).toArrayValueObject()).toBe(arrays[2])
  })

  it('restores the stock reads when disposed', () => {
    const proto = RangeReferenceObject.prototype as unknown as Record<string, unknown>
    const before = proto.toArrayValueObject
    installReferenceReadFastPath().dispose()
    expect(proto.toArrayValueObject).toBe(before)
  })
})
