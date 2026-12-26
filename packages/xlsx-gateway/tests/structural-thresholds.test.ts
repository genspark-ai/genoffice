/**
 * A color scale, a data bar or an icon set can take its limits from cells:
 * `<cfvo type="formula" val="$H$20"/>`. They have to follow those cells, like the
 * formulas of the other conditional formats.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import { applyCellEditsToXlsx, assertOnlyTouchedEntriesChanged } from '../src/gateway/xlsx-gateway'
import {
  applyStructuralOps,
  shiftCrossSheetFormulas,
  type StructuralOp,
} from '../src/gateway/xlsx-structure'

/** A sheet with a format on B2:B9 that has these limits. No test moves those cells. */
const sheet = (...limits: string[]): string =>
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<sheetData><row r="2"><c r="B2"><v>7</v></c></row></sheetData>' +
  '<conditionalFormatting sqref="B2:B9"><cfRule type="iconSet" priority="1"><iconSet>' +
  limits.map((limit) => `<cfvo type="num" val="${limit}" gte="0"/>`).join('') +
  '</iconSet></cfRule></conditionalFormatting><pageMargins left="0.7" right="0.7"/></worksheet>'

const INSERT_COLUMN: StructuralOp[] = [{ kind: 'insert-cols', index: 3, count: 1 }]

describe('limits in cells', () => {
  it.each<[string, StructuralOp[], string]>([
    ['a column is inserted', INSERT_COLUMN, '$I$20'],
    ['rows are inserted', [{ kind: 'insert-rows', index: 11, count: 2 }], '$H$22'],
    ['rows are deleted', [{ kind: 'remove-rows', index: 11, count: 2 }], '$H$18'],
    ['their row is moved', [{ kind: 'move-rows', index: 19, count: 1, before: 14 }], '$H$15'],
    [
      'a column and rows are inserted',
      [...INSERT_COLUMN, { kind: 'insert-rows', index: 11, count: 2 }],
      '$I$22',
    ],
  ])('follow them when %s', (_when, ops, after) => {
    const limits = (cell: string): string[] => [
      '50',
      cell,
      `IF(${cell}&gt;0,LEN(&quot;$H$20&quot;),Other!$H$20)`,
    ]
    expect(applyStructuralOps(sheet(...limits('$H$20')), ops, 'Data')).toBe(sheet(...limits(after)))
  })

  it('follow them on another sheet', () => {
    expect(shiftCrossSheetFormulas(sheet('$H$20', 'Data!$H$20'), 'Data', INSERT_COLUMN)).toBe(
      sheet('$H$20', 'Data!$I$20'),
    )
  })

  it('become #REF! when those are deleted', () => {
    const ops: StructuralOp[] = [{ kind: 'remove-rows', index: 18, count: 2 }]
    expect(applyStructuralOps(sheet('$H$20', 'MAX($H$19:$H$25)'), ops, 'Data')).toBe(
      sheet('#REF!', 'MAX($H$19:$H$23)'),
    )
    expect(shiftCrossSheetFormulas(sheet('Data!$H$20'), 'Data', ops)).toBe(sheet('#REF!'))
  })

  it('stay where they are when a move would tear them apart', () => {
    const ops: StructuralOp[] = [{ kind: 'move-rows', index: 19, count: 1, before: 30 }]
    expect(applyStructuralOps(sheet('$H$20', 'MAX($H$19:$H$25)'), ops, 'Data')).toBe(
      sheet('$H$30', 'MAX($H$19:$H$25)'),
    )
  })
})

describe('a save of a workbook with limits in the cells of a sheet', () => {
  const plan = { renames: [], additions: [], removals: [], order: ['Data', 'Other'] }

  it('moves them on every sheet, and leaves the rest of the file alone', async () => {
    const saved = await applyCellEditsToXlsx(
      await workbook(),
      [],
      [{ sheetName: 'Data', ops: INSERT_COLUMN }],
    )
    expect(() => assertOnlyTouchedEntriesChanged(saved)).not.toThrow()
    expect(await sheets(saved.buffer)).toEqual([sheet('0', '$I$20'), sheet('0', 'Data!$I$20')])
  })

  it('renames the sheet in them', async () => {
    const saved = await applyCellEditsToXlsx(await workbook(), [], [], [], {
      ...plan,
      renames: [{ sheetName: 'Data', newName: 'Q1 & Q2' }],
      order: ['Q1 & Q2', 'Other'],
    })
    expect(() => assertOnlyTouchedEntriesChanged(saved)).not.toThrow()
    expect(await sheets(saved.buffer)).toEqual([
      sheet('0', '$H$20'),
      sheet('0', "'Q1 &amp; Q2'!$H$20"),
    ])
  })

  it('refuses to delete that sheet, as for any other formula', async () => {
    const removal = { ...plan, removals: ['Data'], order: ['Other'] }
    await expect(applyCellEditsToXlsx(await workbook(), [], [], [], removal)).rejects.toThrow(
      'formulas reference "Data"',
    )
  })
})

const sheets = async (xlsx: Buffer): Promise<(string | undefined)[]> => {
  const zip = await JSZip.loadAsync(xlsx)
  return Promise.all([1, 2].map((n) => zip.file(`xl/worksheets/sheet${n}.xml`)?.async('string')))
}

/** The limit of both sheets is H20 of the first one, `Data`. */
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
      `<Override PartName="/xl/worksheets/sheet2.xml" ContentType="${type}.worksheet+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${relations}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml':
      `<workbook xmlns="${main}" xmlns:r="${office}"><sheets>` +
      '<sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels':
      `<Relationships xmlns="${relations}"><Relationship Id="rId1" Type="${office}/worksheet" Target="worksheets/sheet1.xml"/>` +
      `<Relationship Id="rId2" Type="${office}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': sheet('0', '$H$20'),
    'xl/worksheets/sheet2.xml': sheet('0', 'Data!$H$20'),
  }
  const zip = new JSZip()
  for (const [name, xml] of Object.entries(parts)) zip.file(name, xml)
  return zip.generateAsync({ type: 'nodebuffer' })
}
