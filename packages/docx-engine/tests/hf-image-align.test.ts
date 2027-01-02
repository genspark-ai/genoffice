/**
 * Header/footer inline picture lines are picture-only <w:p> paragraphs, so their
 * alignment lives on <w:jc> of that paragraph (genoffice#3540). A picture line
 * centered in the editor must still be centered after save, or Word opens it left.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx, patchHfPictureAlignXml, saveDocx } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const inlinePic = (id: number) =>
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="952500" cy="476250"/>' +
  `<wp:docPr id="${id}" name="Logo"/>` +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing>'

const HEADER_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
  ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
  ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"' +
  ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
  ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<w:p><w:r>${inlinePic(1)}</w:r></w:p>` +
  '<w:p><w:r><w:t>Company name</w:t></w:r></w:p>' +
  `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r>${inlinePic(2)}</w:r></w:p>` +
  '</w:hdr>'

const HEADER_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' +
  '</Relationships>'

const buildHeaderDocx = (headerXml = HEADER_XML) =>
  buildDocx({
    bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p>',
    withImage: true,
    extraRels:
      '<Relationship Id="rId20" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
    sectPrExtra: '<w:headerReference w:type="default" r:id="rId20"/>',
    extraParts: [
      {
        path: 'word/header1.xml',
        xml: headerXml,
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
      },
      {
        path: 'word/_rels/header1.xml.rels',
        xml: HEADER_RELS,
        contentType: 'application/vnd.openxmlformats-package.relationships+xml',
      },
    ],
  })

describe('header/footer picture line alignment (#3540)', () => {
  it.each(['<w:pPr/>', '<w:pPr />', '<w:pPr></w:pPr>'])(
    'reuses the empty paragraph properties %s on consecutive alignments',
    (empty) => {
      const footer = (pPr: string) =>
        `<w:ftr><w:p>\n  ${pPr}<w:r>${inlinePic(1)}</w:r></w:p></w:ftr>`
      const centered = patchHfPictureAlignXml(footer(empty), { 0: 'center' })
      expect(centered).toBe(footer('<w:pPr><w:jc w:val="center"/></w:pPr>'))
      const right = patchHfPictureAlignXml(centered, { 0: 'right' })
      expect(right).toBe(footer('<w:pPr><w:jc w:val="right"/></w:pPr>'))
    },
  )

  it('inserts the live alignment in schema order without editing revision history', () => {
    const history = '<w:pPrChange w:id="1"><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange>'
    const header = (jc: string) =>
      `<w:hdr><w:p><w:pPr><w:spacing w:after="20"/>${jc}<w:rPr/>${history}</w:pPr>` +
      `<w:r>${inlinePic(1)}</w:r></w:p></w:hdr>`
    expect(patchHfPictureAlignXml(header(''), { 0: 'center' })).toBe(
      header('<w:jc w:val="center"/>'),
    )
  })

  it('sets w:jc on picture-only lines by line ordinal, leaving text untouched', () => {
    const out = patchHfPictureAlignXml(HEADER_XML, { 0: 'center', 1: 'left' })
    const paras = out.match(/<w:p[\s>]*(?:(?!<\/w:p>)[\s\S])*<\/w:p>/g)!
    expect(paras).toHaveLength(3)
    expect(paras[0]).toContain('<w:pPr><w:jc w:val="center"/></w:pPr>')
    expect(paras[1]).toBe('<w:p><w:r><w:t>Company name</w:t></w:r></w:p>')
    // line 1 is the second picture line, not the text paragraph
    expect(paras[2]).toContain('<w:pPr><w:jc w:val="left"/></w:pPr>')
    // no duplicate w:jc when replacing an existing value
    expect(paras[2].match(/<w:jc/g)).toHaveLength(1)
  })

  it('skips pictures in table cells and text runs when numbering picture lines', () => {
    const table = `<w:tbl><w:tr><w:tc><w:p><w:r>${inlinePic(3)}</w:r></w:p></w:tc></w:tr></w:tbl>`
    const text = `<w:p><w:r><w:t>Title</w:t>${inlinePic(4)}</w:r></w:p>`
    const header = (props: string) =>
      `<w:hdr>${table}${text}<w:p>${props}<w:r>${inlinePic(5)}</w:r></w:p></w:hdr>`
    expect(patchHfPictureAlignXml(header('<w:pPr/>'), { 0: 'right' })).toBe(
      header('<w:pPr><w:jc w:val="right"/></w:pPr>'),
    )
  })

  it('survives save → reopen as HfImage.align', async () => {
    const parsed = await parseDocx(
      await buildHeaderDocx(HEADER_XML.replace('<w:p>', '<w:p><w:pPr/>')),
    )
    const saved = await saveDocx(parsed, [{ kind: 'original', docxIndex: 0 }], {
      header: {
        text: parsed.headerText ?? '',
        paras: parsed.headerParas ?? undefined,
        pictureOnly: true,
        pictureAlign: { 0: 'center' },
      },
    })
    const headerXml = await (await JSZip.loadAsync(saved)).file('word/header1.xml')!.async('string')
    expect(headerXml.match(/<w:pPr\b/g)).toHaveLength(2)
    expect(headerXml).toContain('<w:jc w:val="center"/>')
    const reopened = await parseDocx(saved)
    expect(reopened.headerImages?.[0]?.align).toBe('center')
    expect(reopened.headerImages?.[1]?.align).toBe('right')
  })

  it('saves edited header text alongside the picture alignment', async () => {
    const parsed = await parseDocx(await buildHeaderDocx())
    const saved = await saveDocx(parsed, [{ kind: 'original', docxIndex: 0 }], {
      header: {
        text: 'Updated name',
        paras: parsed.headerParas!.map((para) => ({ ...para, runs: [{ text: 'Updated name' }] })),
        pictureAlign: { 0: 'center' },
      },
    })
    const reopened = await parseDocx(saved)
    expect(reopened.headerText).toContain('Updated name')
    expect(reopened.headerImages?.map((image) => image.align)).toEqual(['center', 'right'])
  })
})
