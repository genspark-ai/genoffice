import { describe, expect, it } from 'vitest'

import { applyStructuralOps, type StructuralOp } from '../src/gateway/xlsx-structure'

const SHEET = 'Data'

const HEAD =
  '<?xml version="1.0" encoding="UTF-8"?>\n<worksheet xmlns:x14ac="urn:x"><!-- a > b --><dimension ref="A1:D10"/>'
const TAIL = '<pageMargins left="0.7"/><extLst><ext uri="{X}"><v>&lt;row&gt;</v></ext></extLst>\n'

function worksheet(sheetData: string): string {
  return `${HEAD}${sheetData}${TAIL}</worksheet>`
}

function height(start: number, end: number): StructuralOp {
  return { kind: 'set-row-size', start, end, size: 20 }
}

function emptyRows(first: number, last: number, attributes: string): string {
  let rows = ''
  for (let row = first; row <= last; row += 1) rows += `<row r="${row}"${attributes}/>`
  return rows
}

const SIZED = ' ht="20" customHeight="1"'

describe('rows a span op has to materialize', () => {
  it('fills the gaps around existing rows and keeps everything else byte for byte', () => {
    const cells =
      '<c r="A4" s="3" t="inlineStr"><is><t xml:space="preserve"> $&amp; $1 </t></is></c>'
    const before = worksheet(
      `<sheetData>\n <row r="4" spans="1:4" x14ac:dyDescent="0.25">${cells}</row>\n <row r="7"/>\n <row r="12"><c r="A12"><v>9</v></c></row>\n</sheetData>`,
    )
    expect(applyStructuralOps(before, [height(1, 8)], SHEET)).toBe(
      worksheet(
        `<sheetData>\n ${emptyRows(2, 3, SIZED)}<row r="4" spans="1:4" x14ac:dyDescent="0.25"${SIZED}>${cells}</row>\n ` +
          `${emptyRows(5, 6, SIZED)}<row r="7"${SIZED}/>\n ` +
          `${emptyRows(8, 9, SIZED)}<row r="12"><c r="A12"><v>9</v></c></row>\n</sheetData>`,
      ),
    )
  })

  it('appends rows past the last one and opens an empty sheetData', () => {
    const hide: StructuralOp = { kind: 'set-rows-hidden', start: 1, end: 3, hidden: true }
    const added = emptyRows(2, 4, ' hidden="1"')
    expect(
      applyStructuralOps(worksheet('<sheetData><row r="1"/></sheetData>'), [hide], SHEET),
    ).toBe(worksheet(`<sheetData><row r="1"/>${added}</sheetData>`))
    for (const empty of ['<sheetData/>', '<sheetData />']) {
      expect(applyStructuralOps(worksheet(empty), [hide], SHEET)).toBe(
        worksheet(`<sheetData>${added}</sheetData>`),
      )
    }
    expect(() => applyStructuralOps(worksheet(''), [hide], SHEET)).toThrow(
      'Worksheet has no sheetData element.',
    )
  })

  it('places a row before the first greater one when the file is out of order', () => {
    const before = worksheet('<sheetData><row r="3"/><row r="8"/><row r="5"/></sheetData>')
    expect(applyStructuralOps(before, [height(1, 8)], SHEET)).toBe(
      worksheet(
        `<sheetData>${emptyRows(2, 3, SIZED)}${emptyRows(4, 4, SIZED)}${emptyRows(6, 8, SIZED)}` +
          `${emptyRows(5, 5, SIZED)}${emptyRows(9, 9, SIZED)}</sheetData>`,
      ),
    )
  })

  // One rescan of the sheet per missing row makes this span take minutes.
  it('materializes the largest span a save request may carry', () => {
    const before = worksheet('<sheetData><row r="50000"><c r="A50000"/></row></sheetData>')
    const after = applyStructuralOps(before, [height(0, 99_999)], SHEET)
    const expected = worksheet(
      `<sheetData>${emptyRows(1, 49_999, SIZED)}<row r="50000"${SIZED}><c r="A50000"/></row>` +
        `${emptyRows(50_001, 100_000, SIZED)}</sheetData>`,
    )
    // Not toBe: a failure would diff megabytes.
    expect(after === expected).toBe(true)
  })
})
