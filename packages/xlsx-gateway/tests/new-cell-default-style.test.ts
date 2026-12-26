import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import {
  assembleWithJsZip,
  createBufferEntrySource,
  planCellEditsToXlsx,
  type BulkConstantFill,
  type CellEdit,
  type SheetStructuralOps,
} from '../src/gateway/xlsx-gateway'
import {
  columnDefaultStyles,
  defaultCellStyle,
  rowDefaultStyle,
} from '../src/gateway/xlsx-default-style'

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`
const PACKAGE_RELS = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
const WORKBOOK = `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
</workbook>`
const WORKBOOK_RELS = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
// xf 1 centered, xf 2 yellow fill, xf 3 right-aligned, xf 4 two decimals.
const STYLES = `<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center"/></xf><xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="right"/></xf><xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`

// B centered, C yellow, E:H two decimals; row 5 right-aligned, row 6 carries a
// stale s without customFormat, row 7 names xf 0 with customFormat.
const COLS =
  '<cols><col min="2" max="2" width="13" style="1" customWidth="1"/><col width="13" customWidth="1" style="2" min="3" max="3"/><col min="5" max="8" width="9" style="4"/></cols>'
const ROWS =
  '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>' +
  '<row r="5" customFormat="1" s="3"><c r="A5" s="3"><v>5</v></c></row>' +
  '<row r="6" s="3"/>' +
  '<row r="7" s="0" customFormat="1"/>' +
  '<row r="8" s="3" customFormat="true"/>'

function worksheet(cols = COLS, rows = ROWS): string {
  return `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B8"/>${cols}<sheetData>${rows}</sheetData></worksheet>`
}

async function fixture(sheetXml = worksheet()): Promise<Buffer> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', CONTENT_TYPES)
  zip.file('_rels/.rels', PACKAGE_RELS)
  zip.file('xl/workbook.xml', WORKBOOK)
  zip.file('xl/_rels/workbook.xml.rels', WORKBOOK_RELS)
  zip.file('xl/styles.xml', STYLES)
  zip.file('xl/worksheets/sheet1.xml', sheetXml)
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

function value(address: string, cellValue: string | number | null, extra = {}): CellEdit {
  const match = /^([A-Z]+)(\d+)$/.exec(address)
  let column = 0
  for (const letter of match?.[1] ?? '') column = column * 26 + (letter.charCodeAt(0) - 64)
  return {
    sheetName: 'Data',
    row: Number(match?.[2]) - 1,
    column: column - 1,
    writeValue: true,
    cell: { value: cellValue },
    ...extra,
  }
}

async function save(
  edits: readonly CellEdit[],
  options: {
    sheetXml?: string
    ops?: readonly SheetStructuralOps[]
    fills?: readonly BulkConstantFill[]
  } = {},
): Promise<{ sheet: string; styles: string }> {
  const source = await fixture(options.sheetXml)
  const unset = undefined
  const plan = await planCellEditsToXlsx(
    await createBufferEntrySource(source),
    edits,
    options.ops ?? [],
    ...([unset, unset, unset, unset, unset, unset, unset, unset, unset] as const),
    ...([unset, unset, unset, unset, unset, unset, unset, unset, unset] as const),
    ...([unset, unset, unset] as const),
    options.fills ?? [],
  )
  const zip = await JSZip.loadAsync((await assembleWithJsZip(source, plan)).buffer)
  return {
    sheet: (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '',
    styles: (await zip.file('xl/styles.xml')?.async('string')) ?? '',
  }
}

function cell(sheet: string, address: string): string | undefined {
  return new RegExp(`<c\\b[^>]*\\br="${address}"[^>]*?(?:/>|>[\\s\\S]*?</c>)`).exec(sheet)?.[0]
}

function xf(styles: string, index: number): string {
  const body = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] ?? ''
  return [...body.matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)][index]?.[0] ?? ''
}

function styleOf(cellXml: string | undefined): number | undefined {
  const index = /\ss="(\d+)"/.exec(cellXml?.slice(0, cellXml.indexOf('>')) ?? '')?.[1]
  return index === undefined ? undefined : Number(index)
}

describe('default style lookup', () => {
  it('reads a row style only with customFormat', () => {
    expect(rowDefaultStyle('<row r="5" customFormat="1" s="3">')).toBe(3)
    expect(rowDefaultStyle('<row r="8" s="3" customFormat="true"/>')).toBe(3)
    expect(rowDefaultStyle('<row r="7" s="0" customFormat="1"/>')).toBeUndefined()
    expect(rowDefaultStyle('<row r="6" s="3"/>')).toBeUndefined()
    expect(rowDefaultStyle('<row r="6" s="3" customFormat="0">')).toBeUndefined()
    expect(rowDefaultStyle('')).toBeUndefined()
  })

  it('reads column styles across spans, whatever the attribute order', () => {
    const column = columnDefaultStyles(worksheet())
    expect([0, 1, 2, 3, 4, 7, 8].map(column)).toEqual([undefined, 1, 2, undefined, 4, 4, undefined])
  })

  it('lets a later styled span win and ignores style 0', () => {
    const column = columnDefaultStyles(
      worksheet(
        '<cols><col min="1" max="16384" style="2"/><col min="2" max="2" style="1"/><col min="3" max="3" style="0"/></cols>',
      ),
    )
    expect([0, 1, 2].map(column)).toEqual([2, 1, 2])
  })

  it('reads a col tag whose attributes start on the next line', () => {
    const column = columnDefaultStyles(
      worksheet('<cols><col\n  min="2" max="3"\n\tstyle="5"/></cols>'),
    )
    expect([0, 1, 2, 3].map(column)).toEqual([undefined, 5, 5, undefined])
  })

  it('finds a row that omits r by its place after the row before it', () => {
    const xml =
      '<worksheet><sheetData><row r="4"/><row s="6" customFormat="1"/><row r="9" s="7" customFormat="1"/></sheetData></worksheet>'
    expect(defaultCellStyle(xml, 'A5')).toBe(6)
    expect(defaultCellStyle(xml, 'A9')).toBe(7)
    expect(defaultCellStyle(xml, 'A6')).toBeUndefined()
  })

  it('prefers the row over the column', () => {
    const xml = worksheet()
    expect(defaultCellStyle(xml, 'B5')).toBe(3)
    expect(defaultCellStyle(xml, 'B6')).toBe(1)
    expect(defaultCellStyle(xml, 'B7')).toBe(1)
    expect(defaultCellStyle(xml, 'B20')).toBe(1)
    expect(defaultCellStyle(xml, 'A20')).toBeUndefined()
  })
})

describe('a cell the save creates keeps the format its row or column gave it', () => {
  it('takes the column style for a typed value, a number and a formula', async () => {
    const { sheet } = await save([
      value('B3', 'text'),
      value('C3', 7),
      { ...value('F3', null), cell: { value: null, formula: '=1+2' } },
      value('H40', 1),
    ])
    expect(cell(sheet, 'B3')).toBe(
      '<c r="B3" s="1" t="inlineStr"><is><t xml:space="preserve">text</t></is></c>',
    )
    expect(cell(sheet, 'C3')).toBe('<c r="C3" s="2"><v>7</v></c>')
    expect(cell(sheet, 'F3')).toBe('<c r="F3" s="4"><f>1+2</f></c>')
    expect(cell(sheet, 'H40')).toBe('<c r="H40" s="4"><v>1</v></c>')
  })

  it('takes the row style in a styled row, also where a styled column crosses it', async () => {
    const { sheet } = await save([value('D5', 'row'), value('B5', 'cross'), value('C8', 'cross')])
    expect(styleOf(cell(sheet, 'D5'))).toBe(3)
    expect(styleOf(cell(sheet, 'B5'))).toBe(3)
    expect(styleOf(cell(sheet, 'C8'))).toBe(3)
    expect(sheet).toContain('<row r="8" s="3" customFormat="true"><c r="C8"')
  })

  it('ignores a row s without customFormat, and a row set to xf 0 as the grid does', async () => {
    const { sheet } = await save([value('B6', 'col'), value('D6', 'none'), value('B7', 'row')])
    expect(styleOf(cell(sheet, 'B6'))).toBe(1)
    expect(styleOf(cell(sheet, 'D6'))).toBeUndefined()
    expect(styleOf(cell(sheet, 'B7'))).toBe(1)
  })

  it('writes no style where neither the row nor the column has one', async () => {
    const { sheet } = await save([value('A3', 'plain'), value('D1', 4), value('J30', 'far')])
    expect(cell(sheet, 'A3')).toBe(
      '<c r="A3" t="inlineStr"><is><t xml:space="preserve">plain</t></is></c>',
    )
    expect(cell(sheet, 'D1')).toBe('<c r="D1"><v>4</v></c>')
    expect(cell(sheet, 'J30')).toBe(
      '<c r="J30" t="inlineStr"><is><t xml:space="preserve">far</t></is></c>',
    )
  })

  it('leaves a cell the file already has on its own format', async () => {
    const { sheet } = await save([value('B1', 9), value('A5', 6)])
    expect(cell(sheet, 'B1')).toBe('<c r="B1"><v>9</v></c>')
    expect(cell(sheet, 'A5')).toBe('<c r="A5" s="3"><v>6</v></c>')
    expect(cell(sheet, 'A1')).toBe('<c r="A1"><v>1</v></c>')
  })

  it('merges a format change onto the row or column style', async () => {
    const bold = { style: { bold: true } }
    const { sheet, styles } = await save([
      { ...value('C4', null), writeValue: false, ...bold },
      { ...value('D5', 'x'), ...bold },
      { ...value('A4', null), writeValue: false, ...bold },
    ])
    const column = xf(styles, styleOf(cell(sheet, 'C4')) ?? -1)
    expect(column).toContain('fillId="2"')
    expect(column).not.toContain('fontId="0"')
    const row = xf(styles, styleOf(cell(sheet, 'D5')) ?? -1)
    expect(row).toContain('<alignment horizontal="right"/>')
    expect(row).not.toContain('fontId="0"')
    const plain = xf(styles, styleOf(cell(sheet, 'A4')) ?? -1)
    expect(plain).toContain('fillId="0"')
    expect(plain).not.toContain('alignment')
  })

  it('drops the row or column alignment when the cell is set back to the default', async () => {
    const general = { style: { horizontalAlignment: 'general', verticalAlignment: null } } as const
    const { sheet, styles } = await save([
      { ...value('B4', 'pasted'), ...general },
      { ...value('C4', 'pasted'), ...general },
      { ...value('A5', 5), ...general },
    ])
    expect(xf(styles, styleOf(cell(sheet, 'B4')) ?? -1)).not.toContain('alignment')
    expect(styleOf(cell(sheet, 'C4'))).toBe(2)
    expect(xf(styles, styleOf(cell(sheet, 'A5')) ?? -1)).not.toContain('alignment')
  })

  it('lands on the row or column xf when the edit also names the alignment they show', async () => {
    const center = { style: { horizontalAlignment: 'center' } } as const
    const right = { style: { horizontalAlignment: 'right' } } as const
    const { sheet, styles } = await save([
      { ...value('B1', 9), styleReset: true, ...center },
      { ...value('B4', null), writeValue: false, ...center },
      { ...value('B5', 'cross'), styleReset: true, ...right },
      { ...value('A5', 5), styleReset: true, ...right },
    ])
    expect(styleOf(cell(sheet, 'B1'))).toBe(1)
    expect(styleOf(cell(sheet, 'B4'))).toBe(1)
    expect(styleOf(cell(sheet, 'B5'))).toBe(3)
    expect(styleOf(cell(sheet, 'A5'))).toBe(3)
    expect(styles).toContain('<cellXfs count="5">')
  })

  it('falls back to the row or column style when the format is cleared', async () => {
    const reset = { styleReset: true }
    const { sheet } = await save([
      { ...value('C4', 'typed'), ...reset },
      { ...value('C9', null), ...reset },
      { ...value('A5', null), ...reset },
      { ...value('A1', null), ...reset },
      { ...value('A9', null), ...reset },
    ])
    expect(styleOf(cell(sheet, 'C4'))).toBe(2)
    expect(cell(sheet, 'C9')).toBe('<c r="C9" s="2"/>')
    expect(cell(sheet, 'A5')).toBe('<c r="A5" s="3"/>')
    expect(cell(sheet, 'A1')).toBe('<c r="A1" s="0"/>')
    expect(cell(sheet, 'A9')).toBe('<c r="A9" s="0"/>')
  })

  it('creates nothing for a cleared cell that never existed', async () => {
    const { sheet } = await save([value('C4', null), value('D5', null)])
    expect(cell(sheet, 'C4')).toBeUndefined()
    expect(cell(sheet, 'D5')).toBeUndefined()
  })

  it('keeps the style through type, clear, retype', async () => {
    const { sheet } = await save([value('C4', 'a'), value('C4', null), value('C4', 'b')])
    expect(cell(sheet, 'C4')).toBe(
      '<c r="C4" s="2" t="inlineStr"><is><t xml:space="preserve">b</t></is></c>',
    )
  })

  it('styles the cells a bulk fill creates', async () => {
    const { sheet } = await save([], {
      fills: [
        { sheetName: 'Data', startRow: 2, endRow: 4, startColumn: 0, endColumn: 2, value: 1 },
      ],
    })
    expect(cell(sheet, 'A3')).toBe('<c r="A3"><v>1</v></c>')
    expect(cell(sheet, 'B3')).toBe('<c r="B3" s="1"><v>1</v></c>')
    expect(cell(sheet, 'C4')).toBe('<c r="C4" s="2"><v>1</v></c>')
    expect(cell(sheet, 'A5')).toBe('<c r="A5" s="3"><v>1</v></c>')
    expect(cell(sheet, 'B5')).toBe('<c r="B5" s="3"><v>1</v></c>')
  })

  it('follows rows and columns moved by the same save', async () => {
    const { sheet } = await save(
      [value('D6', 'moved row'), value('D5', 'new row'), value('D3', 'moved column')],
      {
        ops: [
          {
            sheetName: 'Data',
            ops: [
              { kind: 'insert-rows', index: 4, count: 1 },
              { kind: 'insert-cols', index: 1, count: 1 },
            ],
          },
        ],
      },
    )
    expect(styleOf(cell(sheet, 'D6'))).toBe(3)
    expect(styleOf(cell(sheet, 'D5'))).toBe(2)
    expect(styleOf(cell(sheet, 'D3'))).toBe(2)
  })

  it('starts from a column format set in the same save', async () => {
    const { sheet, styles } = await save([value('J3', 'new')], {
      ops: [
        {
          sheetName: 'Data',
          ops: [{ kind: 'set-col-style', start: 9, end: 9, style: { bold: true } }],
        },
      ],
    })
    const index = styleOf(cell(sheet, 'J3'))
    expect(index).toBeGreaterThan(4)
    expect(xf(styles, index ?? -1)).not.toContain('fontId="0"')
  })
})
