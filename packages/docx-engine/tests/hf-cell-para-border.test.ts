import { describe, expect, it } from 'vitest'
import { parseDocx } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const HEADER_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:tbl><w:tblPr><w:tblW w:w="8277" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6802"/><w:gridCol w:w="1475"/></w:tblGrid>' +
  '<w:tr><w:tc><w:tcPr><w:tcW w:w="6802" w:type="dxa"/></w:tcPr>' +
  '<w:p><w:r><w:t>Title</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:tcPr><w:tcW w:w="1475" w:type="dxa"/></w:tcPr>' +
  '<w:p><w:pPr><w:pBdr>' +
  '<w:top w:val="single" w:sz="12" w:space="1" w:color="000000"/>' +
  '<w:left w:val="single" w:sz="12" w:space="1" w:color="000000"/>' +
  '<w:bottom w:val="single" w:sz="12" w:space="1" w:color="000000"/>' +
  '<w:right w:val="single" w:sz="12" w:space="1" w:color="000000"/>' +
  '</w:pBdr><w:ind w:start="113" w:end="113"/><w:jc w:val="center"/></w:pPr><w:r><w:t>1</w:t></w:r></w:p></w:tc>' +
  '</w:tr></w:tbl><w:p/></w:hdr>'

describe('header table cell paragraph border', () => {
  it('carries w:pBdr and the right indent into the cell paragraph props', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p>',
        extraRels:
          '<Relationship Id="rId20" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
        sectPrExtra: '<w:headerReference w:type="default" r:id="rId20"/>',
        extraParts: [
          {
            path: 'word/header1.xml',
            xml: HEADER_XML,
            contentType:
              'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
          },
        ],
      }),
    )
    const row = Object.values(doc.hfParts ?? {})[0]?.paras[0]
    const plain = row?.cells?.[0].paraProps?.[0]
    expect(plain?.borders).toBeUndefined()
    const boxed = row?.cells?.[1].paraProps?.[0]
    expect(boxed).toMatchObject({ align: 'center', indentLeft: 113, indentRight: 113 })
    expect(boxed?.borders?.split('').sort().join('')).toBe('blrt')
    expect(boxed?.borderLines?.t).toMatchObject({ szPt: 1.5, spacePt: 1 })
  })
})
