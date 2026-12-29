/**
 * No column is called YTD, so Excel allows the name YTD2024. The save took it for a
 * cell, and one inserted row made it YTD2025. JAN:DEC!B5, the cell B5 of all sheets
 * from JAN to DEC, and [1]Data!B5, a cell of another workbook, went wrong as well.
 */
import { describe, expect, it } from 'vitest'

import { offsetFormulaRefs } from '../src/domain/formula-shift'
import { applyDefinedNamesState } from '../src/gateway/xlsx-defined-names'
import { renameSheetInFormula } from '../src/gateway/xlsx-sheets'
import {
  applyStructuralOps,
  type StructuralOp,
  translateSharedFormula,
} from '../src/gateway/xlsx-structure'

const worksheet = (rows: string): string => `<worksheet><sheetData>${rows}</sheetData></worksheet>`

/** What becomes of the formula in G9 of the sheet Data. */
function after(op: StructuralOp, formula: string): string | undefined {
  const xml = worksheet(`<row r="9"><c r="G9"><f>${formula}</f><v>1</v></c></row>`)
  return /<f>(.*)<\/f>/.exec(applyStructuralOps(xml, [op], 'Data'))?.[1]
}

describe('a formula with something that only looks like a cell', () => {
  it.each([
    ['a name past the last column', 'B5*YTD2024', 'B6*YTD2024', 'C5*YTD2024', 'B4*YTD2024'],
    [
      'a name past the last row',
      'B5*ACT2024001',
      'B6*ACT2024001',
      'C5*ACT2024001',
      'B4*ACT2024001',
    ],
    ['a name with a dot', 'B5*FY24.Budget', 'B6*FY24.Budget', 'C5*FY24.Budget', 'B4*FY24.Budget'],
    [
      'a range up to a name',
      'SUM(B5:YTD2024)',
      'SUM(B6:YTD2024)',
      'SUM(C5:YTD2024)',
      'SUM(B4:YTD2024)',
    ],
    [
      'sheets with short names',
      'B5-SUM(JAN:DEC!B5)',
      'B6-SUM(JAN:DEC!B5)',
      'C5-SUM(JAN:DEC!B5)',
      'B4-SUM(JAN:DEC!B5)',
    ],
    [
      'another workbook with a sheet Data',
      'B5-[1]Data!B5',
      'B6-[1]Data!B5',
      'C5-[1]Data!B5',
      'B4-[1]Data!B5',
    ],
  ])('%s: only the cells of this sheet move', (_what, formula, row, column, removed) => {
    expect(after({ kind: 'insert-rows', index: 1, count: 1 }, formula)).toBe(row)
    expect(after({ kind: 'insert-cols', index: 1, count: 1 }, formula)).toBe(column)
    expect(after({ kind: 'remove-rows', index: 1, count: 1 }, formula)).toBe(removed)
  })

  it('knows the last cell of a sheet', () => {
    const removeRow: StructuralOp = { kind: 'remove-rows', index: 1, count: 1 }
    expect(after(removeRow, 'XFD1048576+XFE9+A1048577')).toBe('XFD1048575+XFE9+A1048577')
  })

  it.each([
    ['B5*YTD2024', 'B6*YTD2024'],
    ['B5*FY24.Budget', 'B6*FY24.Budget'],
    ['SUM(JAN:DEC!B5)', 'SUM(JAN:DEC!B6)'],
    ['[1]Data!B5', '[1]Data!B6'],
  ])('is %s in one cell and %s in the cell below', (formula, below) => {
    expect(offsetFormulaRefs(formula, 1, 0)).toBe(below) // on the screen
    expect(translateSharedFormula(formula, 1, 0)).toBe(below) // in the save
  })

  it('stays the same when the sheet Data gets another name', () => {
    expect(renameSheetInFormula('Data!B5-[1]Data!B5', 'Data', 'Sales')).toBe('Sales!B5-[1]Data!B5')
  })
})

it('saves such names after a change in the Name Manager, but no names of cells', () => {
  const save = (name: string): string =>
    applyDefinedNamesState('<workbook><sheets/></workbook>', {
      names: [{ name, formula: 'Data!$B$1' }],
      preserveNames: [],
    })
  for (const name of ['YTD2024', 'ytd2024', 'ACT2024001', 'XFE1', 'A1048577']) {
    expect(save(name)).toContain(`<definedName name="${name}">Data!$B$1</definedName>`)
  }
  for (const name of ['TAX2024', 'tax2024', 'XFD1048576', 'R1C1', 'c']) {
    expect(() => save(name)).toThrow(/not a valid defined name/)
  }
})

it('keeps the rows of sums over several sheets when a row is inserted between them', () => {
  const sums = worksheet(
    '<row r="3"><c r="D3"><f t="shared" ref="D3:D5" si="0">SUM(JAN:DEC!B3)</f><v>1</v></c></row>' +
      '<row r="4"><c r="D4"><f t="shared" si="0"/><v>2</v></c></row>' +
      '<row r="5"><c r="D5"><f t="shared" si="0"/><v>3</v></c></row>',
  )
  expect(applyStructuralOps(sums, [{ kind: 'insert-rows', index: 4, count: 1 }], 'Data')).toBe(
    worksheet(
      '<row r="3"><c r="D3"><f>SUM(JAN:DEC!B3)</f><v>1</v></c></row>' +
        '<row r="4"><c r="D4"><f>SUM(JAN:DEC!B4)</f><v>2</v></c></row>' +
        '<row r="6"><c r="D6"><f>SUM(JAN:DEC!B5)</f><v>3</v></c></row>',
    ),
  )
})
