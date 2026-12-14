import { describe, expect, it } from 'vitest'
import {
  effectiveCellBorders,
  effectiveCellFill,
  generateTableModelXml,
  styledCell,
  type TableStyleDisplay,
} from '../src/index'

const LOOK = {
  firstRow: true,
  lastRow: true,
  firstColumn: false,
  lastColumn: false,
  bandedRows: true,
  bandedColumns: false,
}
const DISPLAY: TableStyleDisplay = {
  firstRow: { fill: '156082', bold: true, color: 'FFFFFF' },
  lastRow: { bold: true, borders: { top: { style: 'double', szEighths: 4, color: '156082' } } },
  band1Fill: 'C1E4F5',
}

describe('styledCell', () => {
  it('gives a vertically merged cell reaching the last row the Total Row format', () => {
    // rows 1..3 of a 4-row table, starting on a band row
    const merged = styledCell(DISPLAY, LOOK, {
      row: 1,
      rowSpan: 3,
      rows: 4,
      col: 0,
      span: 1,
      cols: 2,
    })
    expect(merged.bold).toBe(true)
    expect(merged.borders?.top?.style).toBe('double')
    const single = styledCell(DISPLAY, LOOK, { row: 1, rows: 4, col: 0, span: 1, cols: 2 })
    expect(single.bold).toBe(false)
    expect(single.fill).toBe('C1E4F5')
  })

  it('lets the first row beat the bands', () => {
    const header = styledCell(DISPLAY, LOOK, { row: 0, rows: 4, col: 1, span: 1, cols: 2 })
    expect(header).toMatchObject({ fill: '156082', bold: true, color: 'FFFFFF' })
  })

  it('gives nothing without a style', () => {
    expect(styledCell(undefined, LOOK, { row: 0, rows: 1, col: 0, span: 1, cols: 1 })).toEqual({
      fill: null,
      borders: null,
      bold: false,
      color: null,
      cellMarTwips: null,
    })
  })
})

describe("a cell's own formatting over its style", () => {
  it('draws its own fill and lines over the style layer', () => {
    const line = { style: 'single', szEighths: 4, color: '000000' }
    const red = { style: 'single', szEighths: 18, color: 'FF0000' }
    expect(effectiveCellFill({ styleFill: 'C1E4F5' })).toBe('C1E4F5')
    expect(effectiveCellFill({ fill: 'FFFF00', styleFill: 'C1E4F5' })).toBe('FFFF00')
    expect(
      effectiveCellBorders({ borders: { top: red }, styleBorders: { top: line, bottom: line } }),
    ).toEqual({ top: red, bottom: line })
  })

  it("saves an emptied set of lines by dropping the cell's w:tcBorders", () => {
    const template =
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="18" w:space="0" w:color="FF0000"/></w:tcBorders></w:tcPr>' +
      '<w:p/></w:tc></w:tr></w:tbl>'
    const rawTcPr =
      '<w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="18" w:space="0" w:color="FF0000"/></w:tcBorders></w:tcPr>'
    const kept = generateTableModelXml({ rows: [[{ paras: ['a'], rawTcPr }]] }, template)
    expect(kept).toContain('<w:tcBorders>')
    const cleared = generateTableModelXml(
      { rows: [[{ paras: ['a'], rawTcPr, borders: {} }]] },
      template,
    )
    expect(cleared).not.toContain('w:tcBorders')
  })
})
