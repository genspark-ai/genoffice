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

  it('survives save → reopen as HfImage.align', async () => {
    const parsed = await parseDocx(await buildHeaderDocx())
    const saved = await saveDocx(parsed, [{ kind: 'original', docxIndex: 0 }], {
      header: {
        text: parsed.headerText ?? '',
        paras: parsed.headerParas ?? undefined,
        pictureOnly: true,
        pictureAlign: { 0: 'center' },
      },
    })
    const headerXml = await (await JSZip.loadAsync(saved)).file('word/header1.xml')!.async('string')
    expect(headerXml).toContain('<w:jc w:val="center"/>')
    const reopened = await parseDocx(saved)
    expect(reopened.headerImages?.[0]?.align).toBe('center')
    expect(reopened.headerImages?.[1]?.align).toBe('right')
  })
})
