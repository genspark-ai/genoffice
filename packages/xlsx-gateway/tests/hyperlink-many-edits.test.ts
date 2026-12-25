import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import { applyCellEditsToXlsx } from '../src/gateway/xlsx-gateway'
import { applyHyperlinkEdits, type HyperlinkEdit } from '../src/gateway/xlsx-hyperlinks'

/// Every hyperlink edit used to search the whole worksheet and .rels part
/// again. A batch now reads both once; its output must not change.

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG = 'http://schemas.openxmlformats.org/package/2006'
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

const linkRel = (id: number, target: string): string =>
  `<Relationship Id="rId${id}" Type="${REL}/hyperlink" Target="${target}" TargetMode="External"/>`
const rels = (body: string): string =>
  `<Relationships xmlns="${PKG}/relationships">${body}</Relationships>`
const worksheet = (afterCells: string): string =>
  `<worksheet xmlns="${MAIN}" xmlns:r="${REL}">\n  <sheetData>` +
  '<row r="1"><c r="A1"  t="inlineStr"><is><t>ref="A1" &lt;hyperlink/></t></is></c></row>' +
  `</sheetData>${afterCells}</worksheet>`

const LINKS_BEFORE =
  '<hyperlinks>\n<hyperlink ref="A1" r:id="rId2"/>' +
  `<hyperlink ref="B1:C2" r:id="rId3" display='kept'/>` +
  '<hyperlink ref="A2" r:id="rId3"></hyperlink>' +
  '<hyperlink r:id="rId5" ref="A3"/><hyperlink ref="A4" r:id="rId3"/>\n</hyperlinks>'
const LINKS_AFTER =
  '<hyperlinks>\n' +
  `<hyperlink ref="B1:C2" r:id="rId3" display='kept'/>` +
  '<hyperlink ref="A2" r:id="rId3"></hyperlink>\n' +
  '<hyperlink ref="A4" r:id="rId5"/><hyperlink ref="D1" location="S!$A$1"/>' +
  '<hyperlink ref="A1" r:id="rId2"/></hyperlinks>'
const TAIL =
  '<pageMargins left="0.7"/><extLst><ext><x14:hyperlink ref="A1" r:id="rId2"/></ext></extLst>'
const OTHER_RELS =
  `<Relationship Id='rId1' Type='${REL}/drawing' Target='../drawings/drawing1.xml'/>` +
  `<Relationship Id="rId4" Type="${REL}/table" Target="../tables/table1.xml"/>`
const RELS_BEFORE = rels(
  linkRel(2, 'https://old/2') + linkRel(3, 'https://shared') + OTHER_RELS + linkRel(5, 'https://5'),
)
const RELS_AFTER = rels(
  linkRel(3, 'https://shared') +
    OTHER_RELS +
    linkRel(5, 'https://a4/$&amp;') +
    linkRel(2, 'https://z'),
)
const EDITS: readonly HyperlinkEdit[] = [
  { row: 0, column: 0, target: null }, // frees rId2
  { row: 2, column: 0, target: null }, // frees rId5
  { row: 0, column: 0, target: 'https://first' }, // takes rId2
  { row: 3, column: 0, target: 'https://a4/$&' }, // rId3 is shared, so takes rId5
  { row: 0, column: 3, target: '#S!$A$1' },
  { row: 0, column: 0, target: 'https://z' }, // frees and takes rId2 again
]

describe('a batch of hyperlink edits', () => {
  it('reuses freed relationship ids and keeps shared and unrelated ones', () => {
    expect(applyHyperlinkEdits(worksheet(LINKS_BEFORE + TAIL), RELS_BEFORE, EDITS)).toEqual({
      worksheetXml: worksheet(LINKS_AFTER + TAIL),
      relsXml: RELS_AFTER,
      relsChanged: true,
    })
  })

  it('matches applying the same edits one at a time', () => {
    let worksheetXml = worksheet(LINKS_BEFORE + TAIL)
    let relsXml: string | null = RELS_BEFORE
    for (const edit of EDITS) {
      ;({ worksheetXml, relsXml } = applyHyperlinkEdits(worksheetXml, relsXml, [edit]))
    }
    expect({ worksheetXml, relsXml }).toEqual({
      worksheetXml: worksheet(LINKS_AFTER + TAIL),
      relsXml: RELS_AFTER,
    })
  })

  it('edits the first link of a cell when a second one follows the section', () => {
    const stray = '<hyperlink ref="A1" location="stray"/>'
    const edits = ['#a', '#b', '#c', '#d'].map((target) => ({ row: 0, column: 0, target }))
    const patch = applyHyperlinkEdits(worksheet(LINKS_BEFORE + stray), RELS_BEFORE, edits)
    expect(patch.worksheetXml).toContain('<hyperlink ref="A1" location="d"/></hyperlinks>' + stray)
  })

  it('retargets 50,000 links', () => {
    // A scale gate rather than a time budget: searching both parts again for
    // each edit would take hours here.
    const count = 50_000
    const all = (build: (id: number) => string): string =>
      Array.from({ length: count }, (_, index) => build(index + 1)).join('')
    const sheet = worksheet(
      `<hyperlinks>${all((id) => `<hyperlink ref="A${id}" r:id="rId${id}"/>`)}</hyperlinks>`,
    )
    const patch = applyHyperlinkEdits(
      sheet,
      rels(all((id) => linkRel(id, `https://old/${id}`))),
      Array.from({ length: count }, (_, row) => ({
        row,
        column: 0,
        target: `https://new/${row + 1}`,
      })),
    )
    expect(patch.worksheetXml === sheet).toBe(true)
    expect(patch.relsXml === rels(all((id) => linkRel(id, `https://new/${id}`)))).toBe(true)
  }, 60_000)

  it('leaves everything else in the saved workbook byte for byte', async () => {
    const zip = new JSZip()
    zip.file(
      '[Content_Types].xml',
      `<Types xmlns="${PKG}/content-types">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/></Types>',
    )
    zip.file(
      '_rels/.rels',
      rels(`<Relationship Id="rId1" Type="${REL}/x" Target="xl/workbook.xml"/>`),
    )
    zip.file(
      'xl/workbook.xml',
      `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets><calcPr fullCalcOnLoad="1"/></workbook>`,
    )
    zip.file(
      'xl/_rels/workbook.xml.rels',
      rels(`<Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>`),
    )
    zip.file('xl/worksheets/sheet1.xml', worksheet(LINKS_BEFORE + TAIL))
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', RELS_BEFORE)
    zip.file('xl/drawings/drawing1.xml', '<wsDr  odd = "kept"/>')

    const source = await zip.generateAsync({ type: 'nodebuffer' })
    const saved = await applyCellEditsToXlsx(
      source,
      [],
      [],
      [],
      undefined,
      [],
      [{ sheetName: 'S', edits: EDITS }],
    )

    const parts = async (buffer: Buffer): Promise<Record<string, string>> => {
      const opened = await JSZip.loadAsync(buffer)
      const files = Object.values(opened.files).filter((file) => !file.dir)
      return Object.fromEntries(
        await Promise.all(files.map(async (file) => [file.name, await file.async('string')])),
      )
    }
    expect(await parts(saved.buffer)).toEqual({
      ...(await parts(source)),
      'xl/worksheets/sheet1.xml': worksheet(LINKS_AFTER + TAIL),
      'xl/worksheets/_rels/sheet1.xml.rels': RELS_AFTER,
    })
  })
})
