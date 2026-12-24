/**
 * A rule for a whole column runs down to row 1048576, and Excel can't open a
 * file with a row or column beyond the last one. An insert has to leave the end
 * of such a range where it is.
 */
import { describe, expect, it } from 'vitest'

import {
  applyStructuralOps,
  shiftCellArea,
  shiftChartReferences,
  shiftCrossSheetFormulas,
  shiftDefinedNames,
  shiftDrawingAnchors,
  type StructuralOp,
} from '../src/gateway/xlsx-structure'

const INSERT_ROW: StructuralOp[] = [{ kind: 'insert-rows', index: 1, count: 1 }]
const INSERT_COLUMN: StructuralOp[] = [{ kind: 'insert-cols', index: 1, count: 1 }]

const sheet = (rows: string, rest = '', columns = ''): string =>
  `<worksheet>${columns}<sheetData>${rows}</sheetData>${rest}</worksheet>`

describe('an insert into a sheet with ranges down to its end', () => {
  it('keeps the last row of formulas, rules, filters and merged cells', () => {
    const xml = sheet(
      '<row r="1"><c r="A1"><f>SUM(B1:B1048576)+SUM(C2:C$1048576)+SUM(1:1048576)</f></c></row>',
      '<autoFilter ref="A1:C1048576"/><mergeCells count="1"><mergeCell ref="E1048570:E1048576"/></mergeCells>' +
        '<conditionalFormatting sqref="B2:B1048576 D3"><cfRule type="expression" priority="1"><formula>$B2&gt;5</formula></cfRule></conditionalFormatting>' +
        '<dataValidations count="1"><dataValidation type="list" sqref="C2:C1048576"><formula1>$H$1:$H$1048576</formula1></dataValidation></dataValidations>',
    )
    const saved = applyStructuralOps(xml, INSERT_ROW, 'Data')
    expect(saved).toContain('SUM(B1:B1048576)+SUM(C3:C$1048576)+SUM(1:1048576)')
    expect(saved).toContain('<autoFilter ref="A1:C1048576"/>')
    expect(saved).toContain('<mergeCell ref="E1048571:E1048576"/>')
    expect(saved).toContain('sqref="B3:B1048576 D4"')
    expect(saved).toContain('sqref="C3:C1048576"><formula1>$H$1:$H$1048576</formula1>')
  })

  it('keeps the last column', () => {
    const xml = sheet(
      '<row r="1"><c r="A1"><f>SUM(B1:XFD1)+SUM(B:XFD)</f></c></row>',
      '<conditionalFormatting sqref="B2:XFD2"><cfRule type="expression" priority="1"><formula>B$2&gt;5</formula></cfRule></conditionalFormatting>',
      '<cols><col min="1" max="16384" width="9"/></cols>',
    )
    const saved = applyStructuralOps(xml, INSERT_COLUMN, 'Data')
    expect(saved).toContain('<col min="1" max="16384" width="9"/>')
    expect(saved).toContain('SUM(C1:XFD1)+SUM(C:XFD)')
    expect(saved).toContain('sqref="C2:XFD2"')
  })

  it('keeps the last row in other sheets, names, charts and drawings', () => {
    expect(
      shiftCrossSheetFormulas(
        sheet('<row r="1"><c r="A1"><f>COUNTIF(Data!A2:A1048576,1)</f></c></row>'),
        'Data',
        INSERT_ROW,
      ),
    ).toContain('COUNTIF(Data!A3:A1048576,1)')
    const name = '<definedName name="_xlnm.Print_Area" localSheetId="0">'
    expect(shiftDefinedNames(`${name}Data!$A$1:$C$1048576</definedName>`, 'Data', INSERT_ROW)).toBe(
      `${name}Data!$A$1:$C$1048576</definedName>`,
    )
    expect(shiftChartReferences('<c:f>Data!$B$2:$B$1048576</c:f>', 'Data', INSERT_ROW)).toBe(
      '<c:f>Data!$B$3:$B$1048576</c:f>',
    )
    const mark = (kind: string, row: number): string =>
      `<xdr:${kind}><xdr:col>1</xdr:col><xdr:row>${row}</xdr:row></xdr:${kind}>`
    expect(shiftDrawingAnchors(mark('from', 1_048_570) + mark('to', 1_048_575), INSERT_ROW)).toBe(
      mark('from', 1_048_571) + mark('to', 1_048_575),
    )
    const whole = { startRow: 1, endRow: 1_048_575, startColumn: 0, endColumn: 0 }
    expect(shiftCellArea(whole, INSERT_ROW)).toEqual({ ...whole, startRow: 2 })
  })

  it('saves two inserts next to a shared formula for the whole column', () => {
    const shared = '<f t="shared" ref="B2:B3" si="0">COUNTIF(A$2:A$1048576,A2)</f>'
    const xml = sheet(
      `<row r="2"><c r="B2">${shared}</c></row><row r="3"><c r="B3"><f t="shared" si="0"/></c></row>`,
    )
    const saved = applyStructuralOps(xml, [...INSERT_ROW, ...INSERT_ROW], 'Data')
    expect(saved).toContain('ref="B4:B5" si="0">COUNTIF(A$4:A$1048576,A4)</f>')
  })

  it('drops blank rows and cells that no longer fit', () => {
    const rows =
      '<row r="1"><c r="A1"><v>1</v></c><c r="XFD1" s="2"/></row><row r="1048576" ht="20"><c r="A1048576" s="1"/></row>'
    expect(applyStructuralOps(sheet(rows), INSERT_ROW, 'Data')).toBe(
      sheet('<row r="1"><c r="A1"><v>1</v></c><c r="XFD1" s="2"/></row>'),
    )
    expect(applyStructuralOps(sheet(rows), INSERT_COLUMN, 'Data')).not.toContain('XFD1')
  })

  it.each([
    ['a row with a value', '<row r="1048576"><c r="A1048576"><v>7</v></c></row>', INSERT_ROW],
    ['a cell with text', '<row r="1"><c r="XFD1" t="s"><v>0</v></c></row>', INSERT_COLUMN],
    ['a cell that a formula needs', '<row r="1"><c r="A1"><f>A1048576</f></c></row>', INSERT_ROW],
  ])('refuses to push off %s', (_what, rows, ops) => {
    expect(() => applyStructuralOps(sheet(rows), ops, 'Data')).toThrow(/off the end of the sheet/)
  })
})
