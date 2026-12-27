import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  assembleWithJsZip,
  createBufferEntrySource,
  planCellEditsToXlsx,
} from '../src/gateway/xlsx-gateway'
import { applyPageSetupState } from '../src/gateway/xlsx-page-setup'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006'
const SHEET = 'xl/worksheets/sheet1.xml'
const ROWS = '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'

async function saveWithCellEdit(beforeRows: string): Promise<string> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    `<Types xmlns="${PACKAGE}/content-types">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      `<Override PartName="/${SHEET}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  )
  zip.file(SHEET, `<worksheet xmlns="${MAIN}">${beforeRows}${ROWS}</worksheet>`)
  const source = await zip.generateAsync({ type: 'nodebuffer' })
  const plan = await planCellEditsToXlsx(await createBufferEntrySource(source), [
    { sheetName: 'Data', row: 2, column: 1, writeValue: true, cell: { value: 7 } },
  ])
  const saved = await JSZip.loadAsync((await assembleWithJsZip(source, plan)).buffer)
  return saved.file(SHEET)!.async('string')
}

describe('a dimension added to a sheet that has none', () => {
  it.each([
    '<sheetPr><outlinePr summaryBelow="1"/><pageSetUpPr/></sheetPr>',
    '<sheetPr codeName="Sheet1"/>',
    '<sheetPr></sheetPr>',
    '',
  ])('follows sheetPr %s', async (sheetPr) => {
    expect(await saveWithCellEdit(sheetPr)).toContain(
      `<worksheet xmlns="${MAIN}">${sheetPr}<dimension ref="A1:B3"/><sheetData>`,
    )
  })
})

describe('fit to page on a sheetPr without pageSetUpPr', () => {
  const FIT = '<pageSetUpPr fitToPage="1"/>'
  it.each([
    [
      '<sheetPr><tabColor rgb="FF3366FF"/><outlinePr summaryBelow="1"/></sheetPr>',
      `<sheetPr><tabColor rgb="FF3366FF"/><outlinePr summaryBelow="1"/>${FIT}</sheetPr>`,
    ],
    ['<sheetPr codeName="Sheet1"/>', `<sheetPr codeName="Sheet1">${FIT}</sheetPr>`],
    ['<sheetPr/>', `<sheetPr>${FIT}</sheetPr>`],
    ['', `<sheetPr>${FIT}</sheetPr>`],
  ])('is the last child of %s', (before, after) => {
    const xml = `<worksheet xmlns="${MAIN}">${before}${ROWS}</worksheet>`
    expect(applyPageSetupState(xml, { sheetName: 'Data', fitToPage: true })).toBe(
      `<worksheet xmlns="${MAIN}">${after}${ROWS}</worksheet>`,
    )
  })
})
