/**
 * A rule for a whole column runs down to row 1048576, and Excel can't open a
 * file with a row or column beyond the last one. An insert has to leave the end
 * of such a range where it is.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import { applyCfRules } from '../src/gateway/xlsx-cf'
import { applyDvRules } from '../src/gateway/xlsx-dv'
import { applyCellEditsToXlsx } from '../src/gateway/xlsx-gateway'
import { applyProtectedRanges } from '../src/gateway/xlsx-protection'
import {
  applyStructuralOps,
  shiftCellArea,
  shiftChartReferences,
  shiftCrossSheetFormulas,
  shiftDefinedNames,
  shiftDrawingAnchors,
  type StructuralOp,
} from '../src/gateway/xlsx-structure'

const insertRows = (index: number, count: number): StructuralOp => ({
  kind: 'insert-rows',
  index,
  count,
})
const INSERT_ROW: StructuralOp[] = [insertRows(1, 1)]
const INSERT_COLUMN: StructuralOp[] = [{ kind: 'insert-cols', index: 1, count: 1 }]

const sheet = (rows: string, rest = '', columns = ''): string =>
  `<worksheet>${columns}<sheetData>${rows}</sheetData>${rest}</worksheet>`

/** A sheet with one conditional format. */
const format = (cells: string, formula: string): string =>
  sheet(
    '',
    `<conditionalFormatting sqref="${cells}"><cfRule type="expression" priority="1"><formula>${formula}</formula></cfRule></conditionalFormatting>`,
  )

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
    // data labels from cells
    expect(shiftChartReferences('<c15:f>Data!$B$2:$B$5</c15:f>', 'Data', INSERT_ROW)).toBe(
      '<c15:f>Data!$B$3:$B$6</c15:f>',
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
      '<row r="1"><c r="A1"><v>1</v></c><c r="XFD1" s="2"/></row><row r="1048576" ht="20"><c r="A1048576" s="1"/><c r="B1048576"><v></v></c></row>'
    expect(applyStructuralOps(sheet(rows), INSERT_ROW, 'Data')).toBe(
      sheet('<row r="1"><c r="A1"><v>1</v></c><c r="XFD1" s="2"/></row>'),
    )
    expect(applyStructuralOps(sheet(rows), INSERT_COLUMN, 'Data')).not.toContain('XFD1')
  })

  it('leaves a reference to the cell above, which goes around the end of the sheet', () => {
    const above = format('A1:A1048576', 'A1&lt;&gt;A1048576')
    expect(applyStructuralOps(above, INSERT_ROW, 'Data')).toBe(above)
    expect(applyStructuralOps(format('A1:C9', 'A$1&lt;&gt;XFD$1'), INSERT_COLUMN, 'Data')).toBe(
      format('A1:D9', 'A$1&lt;&gt;XFD$1'),
    )
    const name = '<definedName name="Above">Data!A1048576</definedName>'
    expect(shiftDefinedNames(name, 'Data', INSERT_ROW)).toBe(name)
    const link = sheet(
      '',
      '<hyperlinks><hyperlink ref="A1" location="Data!A1048576"/></hyperlinks>',
    )
    expect(shiftCrossSheetFormulas(link, 'Data', INSERT_ROW)).toBe(link)
  })

  // Inserts from the top down are saved in one pass. Each still counts from the rule's
  // first cell as it was before all of them.
  it.each([
    ['rows above', [insertRows(0, 5)]],
    ['a row below, then rows above', [insertRows(7, 1), insertRows(0, 5)]],
    ['rows above, then a row below', [insertRows(0, 5), insertRows(7, 1)]],
  ])('still compares with the cell above after inserting %s', (_what, ops) => {
    const rule = format('A1:A1048576', 'A1&lt;&gt;A1048576')
    expect(applyStructuralOps(rule, ops, 'Data')).toBe(format('A6:A1048576', 'A6&lt;&gt;A5'))
  })

  it('moves a reference that has gone around the end like any other with the next insert', () => {
    // 9 rows above A9 is the last row. After two rows at the top it is row 2.
    const rule = format('A9:A1048576', 'A9&lt;&gt;A1048576')
    expect(applyStructuralOps(rule, [insertRows(0, 2), insertRows(4, 4)], 'Data')).toBe(
      format('A15:A1048576', 'A15&lt;&gt;A2'),
    )
  })

  it('counts from the top of a range that is written from the bottom up', () => {
    const rule = format('A1048576:A1', 'A1&lt;&gt;A1048576')
    expect(applyStructuralOps(rule, [insertRows(7, 1)], 'Data')).toBe(rule)
  })

  it.each([
    ['a value', '<row r="1048576"><c r="A1048576"><v>7</v></c></row>', INSERT_ROW],
    ['a formula', '<row r="1"><c r="XFD1" s="2"><f>1+1</f><v>2</v></c></row>', INSERT_COLUMN],
    ['a cell that a formula needs', '<row r="1"><c r="A1"><f>A1048576</f></c></row>', INSERT_ROW],
    [
      'a cell that a rule needs',
      '</sheetData><conditionalFormatting sqref="A1"><cfRule><formula>$A$1048576</formula></cfRule></conditionalFormatting><sheetData>',
      INSERT_ROW,
    ],
  ])('refuses to push off %s', (_what, rows, ops) => {
    expect(() => applyStructuralOps(sheet(rows), ops, 'Data')).toThrow(/off the end of the sheet/)
  })
})

/**
 * After an insert, the app sends formulas, names, rules, filters and merged
 * cells as its own model has them, with the end one row or column too far.
 */
describe('a save with ranges from the app that end past the sheet', () => {
  const column = { startRow: 2, endRow: 1_048_576, startColumn: 1, endColumn: 1 }
  const cell = { startRow: 8, endRow: 8, startColumn: 3, endColumn: 3 }
  const formula =
    '=SUM(B3:B$1048577)+SUM(Data!B1048577:B3)+SUM(3:1048577)+SUM($C:XFE)&"B1:B1048577"'
  const onSheet =
    'SUM(B3:B$1048576)+SUM(Data!B1048576:B3)+SUM(3:1048576)+SUM($C:XFD)&amp;"B1:B1048577"'

  it('ends formulas, rules, filters and merged cells on the last row or column', async () => {
    const saved = await applyCellEditsToXlsx(
      await workbook(),
      [
        {
          sheetName: 'Data',
          row: 0,
          column: 0,
          writeValue: true,
          cell: { value: null, formula },
        },
      ],
      [{ sheetName: 'Data', ops: [...INSERT_ROW, { kind: 'merge-cells', range: column }] }],
      [],
      undefined,
      [
        {
          sheetName: 'Data',
          filter: { range: column, columns: [] },
          hiddenRows: [],
          visibilityRange: { ...column, endRow: 4 },
        },
      ],
      [],
      [
        {
          sheetName: 'Data',
          rules: [
            {
              ranges: [column],
              stopIfTrue: false,
              rule: {
                type: 'highlightCell',
                subType: 'formula',
                value: '=B3>MAX(B$3:B$1048577)/2',
                style: {},
              },
            },
          ],
        },
      ],
      [
        {
          sheetName: 'Data',
          rules: [{ ranges: [cell], rule: { type: 'list', formula1: '=$D$1:$D$1048577' } }],
        },
      ],
    )
    const xml = await part(saved.buffer, 'xl/worksheets/sheet1.xml')
    expect(xml).toContain(`<f>${onSheet}</f>`)
    expect(xml).toContain('<autoFilter ref="B3:B1048576"/>')
    expect(xml).toContain('<mergeCell ref="B3:B1048576"/>')
    expect(xml).toContain('<conditionalFormatting sqref="B3:B1048576">')
    expect(xml).toContain('<formula>B3&gt;MAX(B$3:B$1048576)/2</formula>')
    expect(xml).toContain('sqref="D9"><formula1>$D$1:$D$1048576</formula1>')
  })

  it('ends names, print areas and ranges that stay editable there', async () => {
    const names = [{ name: 'Values', formula: '=Data!$B$3:$B$1048577' }]
    const saved = await applyCellEditsToXlsx(
      ...([await workbook(), [], [], [], undefined, [], [], [], [], []] as const),
      { names, preserveNames: [] },
      [{ sheetName: 'Data', printArea: 'A1:C1048577' }],
    )
    const xml = await part(saved.buffer, 'xl/workbook.xml')
    expect(xml).toContain('<definedName name="Values">Data!$B$3:$B$1048576</definedName>')
    expect(xml).toContain("'Data'!$A$1:$C$1048576</definedName>")
    expect(
      applyProtectedRanges(sheet(''), [{ name: 'Input', sqref: 'B1:B1048577 D2:D9' }]),
    ).toContain('sqref="B1:B1048576 D2:D9"')
  })

  it('leaves the items of a list as they are, also if they look like rows', () => {
    const cells = [{ startRow: 0, endRow: 9, startColumn: 1, endColumn: 1 }]
    for (const items of ['1:25000,1:2500000', 'Scale 1:2000000,Scale 1:500']) {
      const rule = { ranges: cells, rule: { type: 'list', formula1: items } }
      expect(applyDvRules(sheet(''), [rule])).toContain(`<formula1>"${items}"</formula1>`)
    }
  })

  // The app has B1:B1048576 for this rule after the insert, too. A rule with an
  // extension is only left alone when both are the same.
  it('keeps the extension of a data bar for a whole column', () => {
    const bar = sheet(
      '',
      '<conditionalFormatting sqref="B1:B1048576"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>' +
        '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{BAR}</x14:id></ext></extLst></cfRule></conditionalFormatting>',
    )
    const rule = {
      ranges: [{ startRow: 0, endRow: 1_048_575, startColumn: 1, endColumn: 1 }],
      stopIfTrue: false,
      rule: {
        type: 'dataBar',
        config: { min: { type: 'min' }, max: { type: 'max' }, positiveColor: '#638EC6' },
      },
    }
    expect(
      applyCfRules(applyStructuralOps(bar, INSERT_ROW, 'Data'), [rule], { internDxf: () => 0 }),
    ).toBe(bar)
  })
})

async function part(xlsx: Buffer, name: string): Promise<string> {
  const text = await (await JSZip.loadAsync(xlsx)).file(name)?.async('string')
  if (text === undefined) throw new Error(`no ${name}`)
  return text
}

async function workbook(): Promise<Buffer> {
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const relations = 'http://schemas.openxmlformats.org/package/2006/relationships'
  const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
  const parts = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${type}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${type}.worksheet+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="${type}.styles+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${relations}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${main}" xmlns:r="${office}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels':
      `<Relationships xmlns="${relations}"><Relationship Id="rId1" Type="${office}/worksheet" Target="worksheets/sheet1.xml"/>` +
      `<Relationship Id="rId2" Type="${office}/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml':
      `<styleSheet xmlns="${main}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills>` +
      '<borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs></styleSheet>',
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${main}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`,
  }
  const zip = new JSZip()
  for (const [name, xml] of Object.entries(parts)) zip.file(name, xml)
  return zip.generateAsync({ type: 'nodebuffer' })
}
