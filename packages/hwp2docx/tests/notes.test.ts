/**
 * Footnotes and endnotes: the text must reach Word's note parts, and each mark
 * must stand where Hangul has it, with the number Hangul shows.
 */

import { readFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx, saveDocx } from '../../docx-engine/src/index'
import { convertHwpToDocx, convertHwpToTiptap, convertHwpxToDocx } from '../src/index'

const NS =
  'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section"' +
  ' xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core"'

const HEADER =
  `<?xml version="1.0" encoding="UTF-8"?><hh:head ${NS}><hh:refList><hh:charProperties>` +
  '<hh:charPr id="0" height="1000" textColor="#000000"/>' +
  '<hh:charPr id="1" height="900" textColor="#0000FF"><hh:bold/></hh:charPr></hh:charProperties>' +
  '<hh:numberings><hh:numbering id="1" start="0"><hh:paraHead start="1" level="1" numFormat="DIGIT">^1.</hh:paraHead></hh:numbering></hh:numberings>' +
  '<hh:paraProperties><hh:paraPr id="0"><hh:align horizontal="LEFT"/></hh:paraPr>' +
  '<hh:paraPr id="1"><hh:heading type="NUMBER" idRef="1" level="0"/></hh:paraPr></hh:paraProperties></hh:refList></hh:head>'

const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
)
const PICTURE =
  '<hp:pic><hp:sz width="7500" height="7500"/><hp:pos treatAsChar="1"/><hc:img binaryItemIDRef="image1"/></hp:pic>'

type Kind = 'foot' | 'end'

const t = (text: string): string => `<hp:t>${text}</hp:t>`
const p = (content: string, char = 0): string =>
  `<hp:p paraPrIDRef="0"><hp:run charPrIDRef="${char}">${content}</hp:run></hp:p>`

/** hp:footNotePr / hp:endNotePr of a section */
const notePr = (
  kind: Kind,
  { type = 'DIGIT', numbering = 'CONTINUOUS', start = 1, place = '' } = {},
): string =>
  `<hp:${kind}NotePr><hp:autoNumFormat type="${type}" userChar="" prefixChar="" suffixChar=")" supscript="0"/>` +
  `<hp:numbering type="${numbering}" newNum="${start}"/><hp:placement place="${place}" beneathText="0"/></hp:${kind}NotePr>`

const secPr = (notes = notePr('foot') + notePr('end')): string =>
  '<hp:secPr><hp:pagePr landscape="WIDELY" width="59528" height="84188"><hp:margin header="4252" footer="4252" gutter="0"' +
  ` left="8504" right="8504" top="5668" bottom="4252"/></hp:pagePr>${notes}</hp:secPr>`

/** the number a note opens with, as Hangul writes it */
const ownNumber = (kind: Kind, n: number, format = ''): string =>
  `<hp:ctrl><hp:autoNum num="${n}" numType="${kind.toUpperCase()}NOTE">` +
  `<hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"${format}/></hp:autoNum></hp:ctrl>`

const rawNote = (kind: Kind, n: number, paragraphs: string, chars = 'suffixChar="41"'): string =>
  `<hp:ctrl><hp:${kind}Note number="${n}" ${chars} instId="0"><hp:subList>${paragraphs}</hp:subList></hp:${kind}Note></hp:ctrl>`
const note = (kind: Kind, n: number, text: string): string =>
  rawNote(kind, n, p(ownNumber(kind, n) + t(` ${text}`)))

const table = (cell: string): string =>
  `<hp:tbl rowCnt="1" colCnt="1"><hp:sz width="10000" height="2000"/><hp:pos treatAsChar="1"/><hp:tr><hp:tc><hp:subList>${p(cell)}</hp:subList>` +
  '<hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="10000" height="2000"/></hp:tc></hp:tr></hp:tbl>'

async function hwpx(...sections: string[]): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('mimetype', 'application/hwp+zip')
  zip.file('Contents/header.xml', HEADER)
  sections.forEach((body, index) =>
    zip.file(
      `Contents/section${index}.xml`,
      `<?xml version="1.0" encoding="UTF-8"?><hs:sec ${NS}>${body}</hs:sec>`,
    ),
  )
  zip.file('BinData/image1.png', PNG)
  return zip.generateAsync({ type: 'uint8array' })
}

/** the text of a fragment: {f1} / {e1} for a mark, # for a note's own number, one line per paragraph */
const flat = (xml: string): string =>
  xml
    .replace(/<w:(f|e)\w+noteReference w:id="(\d+)"\/>/g, '{$1$2}')
    .replace(/<w:(?:foot|end)noteRef\/>/g, '#')
    .replace(/<\/w:p>/g, '\n')
    .replace(/<[^>]+>/g, '')
    .trim()

async function read(docx: Uint8Array) {
  const zip = await JSZip.loadAsync(docx)
  const part = async (name: string) => (await zip.file(`word/${name}`)?.async('string')) ?? ''
  const entries = (xml: string, tag: string) =>
    [...xml.matchAll(new RegExp(`<w:${tag} w:id="\\d+">(.*?)</w:${tag}>`, 'gs'))].map((m) =>
      flat(m[1]),
    )
  const [doc, footnotes, endnotes] = await Promise.all(
    ['document.xml', 'footnotes.xml', 'endnotes.xml'].map(part),
  )
  return {
    zip,
    doc,
    footnotesXml: footnotes,
    body: flat(doc.slice(doc.indexOf('<w:body>'))),
    footnotes: entries(footnotes, 'footnote'),
    endnotes: entries(endnotes, 'endnote'),
    sections: doc.match(/<w:sectPr\b.*?<\/w:sectPr>/gs) ?? [],
    settings: await part('settings.xml'),
    parsed: await parseDocx(docx),
  }
}

async function convert(...sections: string[]) {
  const result = await convertHwpxToDocx(await hwpx(...sections))
  return {
    ...(await read(result.docx)),
    docx: result.docx,
    dropped: Object.fromEntries(result.dropped.map(({ what, count }) => [what, count])),
  }
}

describe('footnotes and endnotes', () => {
  it('keeps the text of a footnote and puts its mark where Hangul has it', async () => {
    const { body, footnotes, dropped, parsed } = await convert(
      p(secPr() + t('앞 문장') + note('foot', 1, '각주 글') + t(' 뒤 문장')),
    )
    expect(body).toBe('앞 문장{f1}) 뒤 문장')
    expect(footnotes).toEqual(['#) 각주 글'])
    expect(dropped).toEqual({})
    expect(parsed.footnotes.map((entry) => entry.text)).toEqual([') 각주 글'])
  })

  it('registers the note parts so that Word finds them', async () => {
    const { zip } = await convert(
      p(secPr() + t('글') + note('foot', 1, '각주') + note('end', 1, '미주')),
    )
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    const types = await zip.file('[Content_Types].xml')!.async('string')
    for (const name of ['footnotes', 'endnotes']) {
      expect(rels).toMatch(new RegExp(`relationships/${name}" Target="${name}.xml"`))
      expect(types).toContain(`PartName="/word/${name}.xml"`)
      const xml = await zip.file(`word/${name}.xml`)!.async('string')
      expect(xml).toContain('<w:separator/>')
      expect(xml).toContain('<w:continuationSeparator/>')
    }
  })

  it('keeps the paragraphs and the character formats of a note', async () => {
    const { footnotes, footnotesXml, doc } = await convert(
      p(
        secPr() +
          t('글') +
          rawNote(
            'foot',
            1,
            p(ownNumber('foot', 1) + t(' 첫 문단')) + p(t('굵은 둘째 문단 &lt;1&gt;'), 1),
          ),
      ),
    )
    expect(footnotes).toEqual(['#) 첫 문단\n굵은 둘째 문단 &lt;1&gt;'])
    const second = footnotesXml.slice(footnotesXml.lastIndexOf('<w:p>'))
    expect(second).toMatch(/<w:b\/>.*<w:color w:val="0000FF"\/>.*<w:sz w:val="18"\/>/)
    // the mark is raised in the text, and the number in the note stands on the line
    expect(doc).toMatch(/<w:vertAlign w:val="superscript"\/><\/w:rPr><w:footnoteReference/)
    expect(footnotesXml).not.toContain('<w:vertAlign')
  })

  it('numbers endnotes the way Hangul does, not in Word’s default Roman numerals', async () => {
    const { body, endnotes, footnotes, sections, dropped } = await convert(
      p(secPr() + t('글') + note('end', 1, '첫 미주') + t('과') + note('end', 2, '둘째 미주')),
    )
    expect(body).toBe('글{e1})과{e2})')
    expect(endnotes).toEqual(['#) 첫 미주', '#) 둘째 미주'])
    expect(footnotes).toEqual([])
    expect(sections[0]).toContain('<w:endnotePr><w:numFmt w:val="decimal"/></w:endnotePr>')
    expect(dropped).toEqual({})
  })

  it('keeps the notes of table cells, captions and text boxes', async () => {
    const caption = `<hp:caption side="BOTTOM"><hp:subList>${p(t('캡션') + note('foot', 2, '캡션 각주'))}</hp:subList></hp:caption>`
    const box = `<hp:rect><hp:drawText><hp:subList>${p(t('상자') + note('foot', 3, '상자 각주'))}</hp:subList></hp:drawText></hp:rect>`
    const { body, footnotes, dropped } = await convert(
      p(secPr() + table(t('셀') + note('foot', 1, '셀 각주'))) +
        p(PICTURE.replace('<hc:img', `${caption}<hc:img`)) +
        p(box),
    )
    expect(body.split('\n').filter(Boolean)).toEqual(['셀{f1})', '캡션{f2})', '상자{f3})'])
    expect(footnotes).toEqual(['#) 셀 각주', '#) 캡션 각주', '#) 상자 각주'])
    expect(dropped).toEqual({ 'textboxes-flattened': 1 })
  })

  it('gives the notes their ids in the order of their marks, which LibreOffice relies on', async () => {
    const box = (text: string) =>
      `<hp:rect><hp:sz width="9000" height="3000"/><hp:pos treatAsChar="1"/><hp:drawText><hp:subList>${p(text)}</hp:subList></hp:drawText></hp:rect>`
    const { body, footnotes } = await convert(
      p(
        secPr() +
          box(t('글상자') + note('foot', 1, '글상자 각주')) +
          t('끝') +
          note('foot', 2, '끝 각주'),
      ),
    )
    // the text box moves behind the paragraph it is anchored in
    expect(body).toBe('끝{f1})\n글상자{f2})')
    expect(footnotes).toEqual(['#) 끝 각주', '#) 글상자 각주'])
  })

  it('writes the characters around a mark that the note states', async () => {
    const both = await convert(
      p(secPr() + rawNote('foot', 1, p(t('글')), 'prefixChar="40" suffixChar="41"')),
    )
    expect(both.body).toBe('({f1})')
    const none = await convert(
      p(secPr() + rawNote('foot', 1, p(t('글')), 'prefixChar="0" suffixChar="0"')),
    )
    expect(none.body).toBe('{f1}')
    // a note whose own number was deleted in Hangul shows none in Word either
    expect(none.footnotes).toEqual(['글'])
  })

  it('takes over number format, start and restart of each section', async () => {
    const first = p(
      secPr(notePr('foot', { type: 'ROMAN_SMALL', numbering: 'ON_SECTION', start: 3 })) +
        t('하나') +
        note('foot', 3, '각주 셋'),
    )
    const second = p(
      secPr(notePr('foot', { type: 'HANGUL_SYLLABLE', numbering: 'ON_PAGE' })) +
        t('둘') +
        note('foot', 1, '각주 가'),
    )
    const { sections, dropped, parsed } = await convert(first, second)
    expect(sections[0]).toContain(
      '<w:footnotePr><w:numFmt w:val="lowerRoman"/><w:numStart w:val="3"/><w:numRestart w:val="eachSect"/></w:footnotePr>',
    )
    expect(sections[1]).toContain(
      '<w:footnotePr><w:numFmt w:val="ganada"/><w:numRestart w:val="eachPage"/></w:footnotePr>',
    )
    expect(parsed.noteNumbers).toMatchObject({ 'footnote:1': 3 })
    expect(dropped).toEqual({})
  })

  it('goes on counting in the next section when Hangul does', async () => {
    const { parsed, sections, dropped } = await convert(
      p(secPr() + t('하나') + note('foot', 1, '각주')),
      p(secPr() + t('둘') + note('foot', 2, '다음 각주')),
    )
    expect(parsed.noteNumbers).toEqual({ 'footnote:1': 1, 'footnote:2': 2 })
    expect(sections.join('')).not.toContain('footnotePr')
    expect(dropped).toEqual({})
  })

  it('starts the numbers over in a section that holds no note itself', async () => {
    const restart = secPr(notePr('foot', { numbering: 'ON_SECTION' }))
    const { parsed, dropped } = await convert(
      p(restart + t('하나') + note('foot', 1, '각주')),
      p(restart + t('각주 없는 구역')),
      p(secPr() + t('셋') + note('foot', 1, '다음 각주')),
    )
    expect(parsed.noteNumbers).toEqual({ 'footnote:1': 1, 'footnote:2': 1 })
    expect(dropped).toEqual({})
  })

  it('leaves the numbered paragraphs of the body as they were', async () => {
    const numbered = (content: string) => p(content).replace('paraPrIDRef="0"', 'paraPrIDRef="1"')
    const { body, footnotes } = await convert(
      numbered(secPr() + t('가') + rawNote('foot', 1, numbered(t('각주')))) + numbered(t('나')),
    )
    expect(body).toBe('1.\u2002가{f1})\n2.\u2002나')
    expect(footnotes).toEqual(['1.\u2002각주'])
  })

  it('reports a number or a number format that Word will show differently', async () => {
    const jump = await convert(
      p(secPr() + note('foot', 1, '하나') + t('글') + note('foot', 7, '일곱')),
    )
    expect(jump.footnotes).toHaveLength(2)
    expect(jump.dropped).toEqual({ 'note-numbers': 1 })
    const format = await convert(
      p(secPr(notePr('foot', { type: 'USER_CHAR' })) + t('글') + note('foot', 1, '하나')),
    )
    expect(format.footnotes).toEqual(['#) 하나'])
    expect(format.dropped).toEqual({ 'note-number-formats': 1 })
  })

  it('sets endnotes at the end of their section when Hangul does', async () => {
    const atEnd = async (place: string) =>
      (await convert(p(secPr(notePr('end', { place })) + t('글') + note('end', 1, '미주'))))
        .settings
    expect(await atEnd('END_OF_SECTION')).toMatch(
      /<w:endnotePr><w:pos w:val="sectEnd"\/><\/w:endnotePr><w:compat>/,
    )
    expect(await atEnd('END_OF_DOCUMENT')).not.toContain('endnotePr')
  })

  it('reports endnotes placed differently from section to section, which Word cannot do', async () => {
    const section = (place: string, n: number) =>
      p(secPr(notePr('end', { place })) + t('글') + note('end', n, '미주'))
    const { endnotes, dropped } = await convert(
      section('END_OF_SECTION', 1),
      section('END_OF_DOCUMENT', 2),
    )
    expect(endnotes).toHaveLength(2)
    expect(dropped).toEqual({ 'endnote-position': 1 })
  })

  it('reports the notes Word has no place for', async () => {
    const header = `<hp:ctrl><hp:header applyPageType="BOTH"><hp:subList>${p(t('머리말') + note('foot', 1, '글'))}</hp:subList></hp:header></hp:ctrl>`
    const nested = rawNote('foot', 1, p(t('바깥') + note('end', 1, '안쪽')))
    const { body, footnotes, endnotes, zip, dropped } = await convert(
      p(secPr() + header + t('본문') + nested),
    )
    expect(body).toBe('본문{f1})')
    expect(footnotes).toEqual(['바깥'])
    expect(endnotes).toEqual([])
    expect(await zip.file('word/header1.xml')!.async('string')).not.toContain('footnoteReference')
    expect(dropped).toEqual({ footnotes: 1, endnotes: 1 })
  })

  it('keeps the text of a note that holds a picture, and reports the picture', async () => {
    const { footnotes, footnotesXml, dropped } = await convert(
      p(secPr() + t('글') + rawNote('foot', 1, p(t('앞') + PICTURE + t('뒤')))),
    )
    expect(footnotes).toEqual(['앞뒤'])
    expect(footnotesXml).not.toContain('<w:drawing')
    expect(dropped).toEqual({ images: 1 })
  })

  it('closes a note that ends on a table with a paragraph', async () => {
    const { footnotesXml, footnotes } = await convert(
      p(secPr() + t('글') + rawNote('foot', 1, p(table(t('각주 표'))))),
    )
    expect(footnotes[0]).toContain('각주 표')
    expect(footnotesXml).toMatch(/<\/w:tbl><w:p[ />].*<\/w:footnote><\/w:footnotes>$/s)
  })

  it('keeps a last line that holds nothing but a mark', async () => {
    const bare = rawNote('foot', 1, p(t('각주')), 'suffixChar="0"')
    const { body, footnotes } = await convert(
      p(secPr() + t('첫 구역')) + p(bare),
      p(secPr() + t('둘째 구역')),
    )
    expect(body.split('\n')).toEqual(['첫 구역', '{f1}', '둘째 구역'])
    expect(footnotes).toEqual(['각주'])
  })

  it('leaves a document without notes as it was', async () => {
    const { zip, doc, settings } = await convert(p(secPr() + t('본문')))
    expect(Object.keys(zip.files).filter((name) => /notes\.xml$/.test(name))).toEqual([])
    expect(doc + settings).not.toMatch(/notePr|noteReference/)
  })

  it('survives a save of the converted file', async () => {
    const { parsed, doc, footnotesXml } = await convert(
      p(secPr() + t('앞') + note('foot', 1, '각주 글') + t('뒤')),
    )
    const saved = await read(
      await saveDocx(
        parsed,
        parsed.blocks
          .filter((block) => !block.hidden)
          .map((block) => ({ kind: 'original', docxIndex: block.docxIndex! })),
        { footnotes: parsed.footnotes },
      ),
    )
    const from = (tag: string, xml: string) => xml.slice(xml.indexOf(tag))
    expect(from('<w:body>', saved.doc)).toBe(from('<w:body>', doc))
    expect(saved.footnotes).toEqual(['#) 각주 글'])
    expect(from('<w:footnotes', saved.footnotesXml)).toBe(from('<w:footnotes', footnotesXml))
  })

  it('reports the notes in the Tiptap output, which has no place for them', async () => {
    const result = await convertHwpToTiptap(
      await hwpx(p(secPr() + t('앞') + note('foot', 1, '각주') + t('뒤'))),
    )
    expect(result.dropped).toEqual([{ what: 'footnotes', count: 1 }])
    const raised = result.doc.content![0].content!.filter((node) =>
      node.marks?.some((mark) => mark.type === 'superscript'),
    )
    expect(raised.map((node) => node.text).join('')).toBe('1)')
  })

  it('reads them from a binary .hwp', async () => {
    const rhwp = await import('@rhwp/core')
    const wasm = createRequire(import.meta.url).resolve('@rhwp/core/rhwp_bg.wasm')
    rhwp.initSync({ module: await readFile(wasm) })
    const scope = globalThis as { measureTextWidth?: unknown }
    scope.measureTextWidth ??= () => 10
    const source = rhwp.HwpDocument.createEmpty()
    source.createBlankDocument()
    source.insertText(0, 0, 0, '첫 문장. 둘째 문장.')
    // the later note goes in first: numbers follow the text, not the order of writing
    for (const [at, text] of [
      [11, '둘째 각주'],
      [4, '첫째 각주'],
    ] as const) {
      const { controlIdx } = JSON.parse(source.insertFootnote(0, 0, at))
      source.insertTextInFootnote(0, 0, controlIdx, 0, 2, text)
    }
    const result = await convertHwpToDocx(source.exportHwp())
    const { body, footnotes } = await read(result.docx)
    expect(result.via).toBe('rhwp')
    expect(body).toBe('첫 문장{f1}). 둘째 문장{f2}).')
    expect(footnotes).toEqual(['#) 첫째 각주', '#) 둘째 각주'])
    expect(result.dropped).toEqual([])
  })
})
