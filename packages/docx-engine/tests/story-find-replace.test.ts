import { describe, expect, it } from 'vitest'
import { findReplaceStoryXml } from '../src/story-find-replace'

const ZW = '\u200b'

describe('findReplaceStoryXml', () => {
  it('edits text inside its run and keeps every other byte', () => {
    const before =
      '<w:hdr><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>' +
      `<w:r><w:rPr><w:b/></w:rPr><w:t>Short${ZW}Title</w:t></w:r></w:p>` +
      '<w:p><w:r><w:t>Untouched</w:t></w:r></w:p></w:hdr>'
    const r = findReplaceStoryXml(before, ZW, '')
    expect(r).toMatchObject({ occurrences: 1, paragraphs: 1 })
    expect(r.xml).toBe(before.replace(ZW, ''))
  })

  it('returns the input string when nothing matches', () => {
    const xml = '<w:hdr><w:p><w:r><w:t>Title</w:t></w:r></w:p></w:hdr>'
    const r = findReplaceStoryXml(xml, 'absent', 'x')
    expect(r.xml).toBe(xml)
    expect(r.occurrences).toBe(0)
  })

  it('a match spanning runs lands in the run it starts in', () => {
    const xml =
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Case No. 12</w:t></w:r>' +
      '<w:r><w:rPr><w:i/></w:rPr><w:t>34 of 2026</w:t></w:r></w:p>'
    const r = findReplaceStoryXml(xml, '1234', '9')
    expect(r.occurrences).toBe(1)
    expect(r.xml).toBe(
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Case No. 9</w:t></w:r>' +
        '<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> of 2026</w:t></w:r></w:p>',
    )
  })

  it('replaces several matches in one run and honours matchCase', () => {
    const xml = '<w:p><w:r><w:t>Draft draft DRAFT</w:t></w:r></w:p>'
    expect(findReplaceStoryXml(xml, 'draft', 'final').xml).toContain('<w:t>Draft final DRAFT</w:t>')
    const loose = findReplaceStoryXml(xml, 'draft', 'final', { matchCase: false })
    expect(loose.occurrences).toBe(3)
    expect(loose.xml).toContain('<w:t>final final final</w:t>')
  })

  it('escapes the replacement and reads entities as text', () => {
    const xml = '<w:p><w:r><w:t>A &amp; B</w:t></w:r></w:p>'
    const r = findReplaceStoryXml(xml, 'A & B', 'C < D')
    expect(r.xml).toBe('<w:p><w:r><w:t>C &lt; D</w:t></w:r></w:p>')
  })

  it('never matches tracked-deleted text and leaves a match across an insertion boundary', () => {
    const xml =
      '<w:p><w:r><w:t xml:space="preserve">keep </w:t></w:r>' +
      '<w:del w:id="1" w:author="A"><w:r><w:delText>gone</w:delText></w:r></w:del>' +
      '<w:moveFrom w:id="2" w:author="A"><w:r><w:t>gone</w:t></w:r></w:moveFrom>' +
      '<w:r><w:t>new</w:t></w:r><w:ins w:id="3" w:author="A"><w:r><w:t>er</w:t></w:r></w:ins></w:p>'
    expect(findReplaceStoryXml(xml, 'gone', 'x').xml).toBe(xml)
    expect(findReplaceStoryXml(xml, 'newer', 'x').xml).toBe(xml)
    const inside = findReplaceStoryXml(xml, 'er', 'ish')
    expect(inside.occurrences).toBe(1)
    expect(inside.xml).toContain('<w:ins w:id="3" w:author="A"><w:r><w:t>ish</w:t></w:r></w:ins>')
  })

  it('leaves field instructions alone and does not join text across a field or a tab', () => {
    const xml =
      '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
      '<w:r><w:t>A</w:t><w:tab/><w:t>GE</w:t></w:r></w:p>'
    expect(findReplaceStoryXml(xml, 'PAGE', 'x').xml).toBe(xml)
    expect(findReplaceStoryXml(xml, 'Page 1', 'x').xml).toBe(xml)
    expect(findReplaceStoryXml(xml, 'AGE', 'x').xml).toBe(xml)
  })

  it('reaches table cells, content controls and hyperlinks', () => {
    const xml =
      '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell old</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
      '<w:sdt><w:sdtPr><w:tag w:val="old"/></w:sdtPr><w:sdtContent>' +
      '<w:p><w:hyperlink r:id="rId1"><w:r><w:t>link old</w:t></w:r></w:hyperlink></w:p>' +
      '</w:sdtContent></w:sdt>'
    const r = findReplaceStoryXml(xml, 'old', 'new')
    expect(r).toMatchObject({ occurrences: 2, paragraphs: 2 })
    expect(r.xml).toBe(xml.replace('cell old', 'cell new').replace('link old', 'link new'))
  })

  it('replaces a text box in both its Choice and Fallback copies and counts it once', () => {
    const box = '<w:txbxContent><w:p><w:r><w:t>Box old</w:t></w:r></w:p></w:txbxContent>'
    const xml =
      '<w:p><w:r><w:t>outer old</w:t></w:r><w:r><mc:AlternateContent>' +
      `<mc:Choice Requires="wps"><w:drawing>${box}</w:drawing></mc:Choice>` +
      `<mc:Fallback><w:pict>${box}</w:pict></mc:Fallback>` +
      '</mc:AlternateContent></w:r><w:r><w:t>tail</w:t></w:r></w:p>'
    const r = findReplaceStoryXml(xml, 'old', 'new')
    expect(r).toMatchObject({ occurrences: 2, paragraphs: 2 })
    expect(r.xml).toBe(xml.replaceAll(' old', ' new'))
    expect(findReplaceStoryXml(xml, 'oldtail', 'x').xml).toBe(xml)
  })

  it('counts a match that only the Fallback copy holds', () => {
    const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
    const xml =
      '<w:p><w:r><mc:AlternateContent>' +
      `<mc:Choice Requires="wps"><w:drawing>${para('shape')}</w:drawing></mc:Choice>` +
      `<mc:Fallback><w:pict>${para('legacy old')}</w:pict></mc:Fallback>` +
      '</mc:AlternateContent></w:r></w:p>'
    const r = findReplaceStoryXml(xml, 'old', 'new')
    expect(r).toMatchObject({ occurrences: 1, paragraphs: 1 })
    expect(r.xml).toBe(xml.replace('legacy old', 'legacy new'))
  })

  it('a second run of the same op changes nothing', () => {
    const xml = `<w:p><w:r><w:t>a${ZW}b${ZW}c</w:t></w:r></w:p>`
    const once = findReplaceStoryXml(xml, ZW, '')
    expect(once.occurrences).toBe(2)
    const twice = findReplaceStoryXml(once.xml, ZW, '')
    expect(twice.xml).toBe(once.xml)
    expect(twice.occurrences).toBe(0)
  })
})
