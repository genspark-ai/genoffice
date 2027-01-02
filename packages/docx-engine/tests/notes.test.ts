import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  generateCaptionXml,
  generateIndexFieldXml,
  nextNoteId,
  parseDocx,
  saveDocx,
  type SaveBlock,
} from '../src/index'
import { buildDocx } from './helpers/build-docx'
import { parseNoteSeparator, parseNotesXml, splitSharedNotes } from '../src/notes'
import { standaloneNoteParagraphReader } from '../src/parse'

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'

const FOOTNOTES_XML =
  XML_DECL +
  '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
  '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
  '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>这是脚注正文</w:t></w:r></w:p></w:footnote>' +
  '</w:footnotes>'

const FOOTNOTE_P =
  '<w:p><w:r><w:t>正文</w:t></w:r>' +
  '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>' +
  '<w:r><w:t>继续</w:t></w:r></w:p>'

const FOOTNOTES_REL =
  '<Relationship Id="rId40" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'

async function buildFootnoteDocx(): Promise<Uint8Array> {
  return buildDocx({
    bodyXml: FOOTNOTE_P,
    extraRels: FOOTNOTES_REL,
    extraParts: [
      {
        path: 'word/footnotes.xml',
        xml: FOOTNOTES_XML,
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
      },
    ],
  })
}

const originalOrder = (doc: Awaited<ReturnType<typeof parseDocx>>): SaveBlock[] =>
  doc.blocks
    .filter((b) => !b.hidden && b.docxIndex !== null)
    .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))

describe('single-quoted note attributes', () => {
  it('skips single-quoted separators and reads single-quoted ids', () => {
    const xml =
      XML_DECL +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      "<w:footnote w:type='separator' w:id='-1'><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
      "<w:footnote w:id='2'><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>detail</w:t></w:r></w:p></w:footnote>" +
      '</w:footnotes>'
    const notes = parseNotesXml(xml, 'footnote', standaloneNoteParagraphReader())
    expect(notes.map((n) => [n.id, n.text])).toEqual([['2', 'detail']])
  })
})

describe('bookmarks inside notes', () => {
  it('names the bookmarks that open in a note, and none on a note without one', () => {
    const xml =
      XML_DECL +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:bookmarkStart w:id="4" w:name="Noted"/><w:r><w:t>first</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p>' +
      "<w:p><w:bookmarkStart w:name='A&amp;B' w:id='5'/><w:bookmarkEnd w:id='5'/></w:p></w:footnote>" +
      '<w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>second</w:t></w:r></w:p></w:footnote>' +
      '</w:footnotes>'
    const notes = parseNotesXml(xml, 'footnote', standaloneNoteParagraphReader())
    expect(notes.map((n) => n.bookmarks)).toEqual([['Noted', 'A&B'], undefined])
  })
})

describe('self-closing note entries', () => {
  it('does not swallow the next entry when an empty note is written as <w:footnote w:id="1"/>', () => {
    const xml =
      XML_DECL +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:id="1"/>' +
      '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>second</w:t></w:r></w:p></w:footnote>' +
      '</w:footnotes>'
    const notes = parseNotesXml(xml, 'footnote', standaloneNoteParagraphReader())
    expect(notes.map((n) => [n.id, n.text])).toEqual([['2', 'second']])
  })
})

describe('Zotero fields inside notes', () => {
  it('flags notes whose body carries a Zotero citation field', () => {
    const zoteroNote =
      '<w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_ITEM CSL_CITATION {} </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(Doe 2020)</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:footnote>'
    const cslNote = zoteroNote
      .replace('w:id="3"', 'w:id="4"')
      .replace('ADDIN ZOTERO_ITEM CSL_CITATION', 'ADDIN CSL_CITATION')
    const notes = parseNotesXml(
      FOOTNOTES_XML.replace('</w:footnotes>', zoteroNote + cslNote + '</w:footnotes>'),
      'footnote',
      standaloneNoteParagraphReader(),
    )
    expect(notes.map((note) => [note.id, note.zoteroField ?? false])).toEqual([
      ['2', false],
      ['3', true],
      ['4', true],
    ])
  })
})

describe('footnotes / endnotes', () => {
  it('parses word/footnotes.xml and keeps the reference paragraph editable', async () => {
    const doc = await parseDocx(await buildFootnoteDocx())
    expect(doc.footnotes).toMatchObject([{ id: '2', text: '\u8fd9\u662f\u811a\u6ce8\u6b63\u6587' }])
    expect(doc.endnotes).toEqual([])
    const p = doc.blocks[0]
    expect(p.type).toBe('paragraph')
    expect(p.runs).toEqual([
      { text: '正文' },
      {
        text: '1',
        noteRef: { kind: 'footnote', id: '2' },
        rawRPr: '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>',
      },
      { text: '继续' },
    ])
  })

  it('an edit to the paragraph keeps the reference run its own rPr', async () => {
    // genoffice#2005: a rebuilt paragraph used to emit the marker as a bare superscript
    const STYLED_REF_P =
      '<w:p><w:r><w:t xml:space="preserve">The court held so. </w:t></w:r>' +
      '<w:r><w:t>.</w:t></w:r>' +
      '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/>' +
      '<w:rFonts w:ascii="Palatino Linotype" w:hAnsi="Palatino Linotype"/>' +
      '<w:color w:val="000000"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>' +
      '<w:footnoteReference w:id="2"/></w:r></w:p>'
    const bytes = await buildDocx({
      bodyXml: STYLED_REF_P,
      extraRels: FOOTNOTES_REL,
      extraParts: [
        {
          path: 'word/footnotes.xml',
          xml: FOOTNOTES_XML,
          contentType:
            'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
        },
      ],
    })
    const doc = await parseDocx(bytes)
    const p = doc.blocks[0]
    const runs = p.runs ?? []
    const refRun = runs.find((r) => r.noteRef)
    expect(refRun?.rawRPr).toContain('w:rStyle w:val="FootnoteReference"')
    // now rebuild the paragraph: the first run's text changes, the marker must not
    runs[0] = { ...runs[0], text: 'The court held that. ' }
    const out = await saveDocx(doc, [{ kind: 'generated', block: { type: 'paragraph', runs } }])
    const xml = await (await JSZip.loadAsync(out)).file('word/document.xml')!.async('string')
    const at = xml.indexOf('<w:footnoteReference')
    const refRunXml = xml.slice(xml.lastIndexOf('<w:r>', at), xml.indexOf('</w:r>', at) + 6)
    expect(refRunXml).toContain('<w:footnoteReference')
    expect(refRunXml).toContain('<w:rStyle w:val="FootnoteReference"/>')
    expect(refRunXml).toContain('w:ascii="Palatino Linotype"')
    expect(refRunXml).toContain('<w:color w:val="000000"/>')
    expect(refRunXml).toContain('<w:sz w:val="26"/>')
  })

  it('adding a note keeps the untouched rich footnote entry byte-identical (surgical rebuild)', async () => {
    // Existing footnote with rich formatting (bold run): after adding a new footnote and
    // regenerating the part, the original entry keeps its bytes
    const RICH_FOOTNOTES =
      XML_DECL +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r>' +
      '<w:r><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr><w:t>加粗红字脚注</w:t></w:r></w:p></w:footnote>' +
      '</w:footnotes>'
    const bytes = await buildDocx({
      bodyXml: FOOTNOTE_P,
      extraRels: FOOTNOTES_REL,
      extraParts: [
        {
          path: 'word/footnotes.xml',
          xml: RICH_FOOTNOTES,
          contentType:
            'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
        },
      ],
    })
    const doc = await parseDocx(bytes)
    const out = await saveDocx(doc, originalOrder(doc), {
      footnotes: [...doc.footnotes, { id: '3', text: '新脚注' }],
    })
    const fnXml = await (await JSZip.loadAsync(out)).file('word/footnotes.xml')!.async('string')
    // Before the surgical fix: the original entry was rebuilt as plain text, losing
    // <w:b/> and the color
    expect(fnXml).toContain(
      '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r>' +
        '<w:r><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr><w:t>加粗红字脚注</w:t></w:r></w:p></w:footnote>',
    )
    expect(fnXml).toContain('新脚注')
  })

  it('untouched footnote paragraphs still save byte-identical', async () => {
    const bytes = await buildFootnoteDocx()
    const doc = await parseDocx(bytes)
    const out = await saveDocx(doc, originalOrder(doc))
    expect(out).toBe(doc.internal.originalBytes)
  })

  it('regenerates footnotes.xml preserving separators, and round-trips a new note', async () => {
    const doc = await parseDocx(await buildFootnoteDocx())
    const newId = nextNoteId(doc.footnotes)
    expect(newId).toBe('3')
    const notes = [...doc.footnotes, { id: newId, text: '新脚注' }]
    const out = await saveDocx(
      doc,
      [
        ...originalOrder(doc),
        {
          kind: 'generated',
          block: {
            type: 'paragraph',
            runs: [{ text: '新段落' }, { text: '2', noteRef: { kind: 'footnote', id: newId } }],
          },
        },
      ],
      { footnotes: notes },
    )
    const zip = await JSZip.loadAsync(out)
    const fnXml = await zip.file('word/footnotes.xml')!.async('string')
    expect(fnXml).toContain('w:type="separator"')
    expect(fnXml).toContain('新脚注')

    const reparsed = await parseDocx(out)
    expect(reparsed.footnotes).toMatchObject([
      { id: '2', text: '这是脚注正文' },
      { id: '3', text: '新脚注' },
    ])
    const last = reparsed.blocks.filter((b) => !b.hidden).at(-1)!
    expect(last.runs).toEqual([
      { text: '新段落' },
      {
        text: '2',
        noteRef: { kind: 'footnote', id: '3' },
        rawRPr: '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>',
      },
    ])
  })

  it('creates word/endnotes.xml with rel + content type when the part is missing', async () => {
    const bytes = await buildDocx({ bodyXml: '<w:p><w:r><w:t>正文</w:t></w:r></w:p>' })
    const doc = await parseDocx(bytes)
    const out = await saveDocx(
      doc,
      [
        {
          kind: 'generated',
          block: {
            type: 'paragraph',
            runs: [{ text: '正文' }, { text: '1', noteRef: { kind: 'endnote', id: '2' } }],
          },
        },
      ],
      { endnotes: [{ id: '2', text: '尾注内容' }] },
    )
    const zip = await JSZip.loadAsync(out)
    const enXml = await zip.file('word/endnotes.xml')!.async('string')
    expect(enXml).toContain('尾注内容')
    expect(enXml).toContain('w:type="separator"')
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    expect(rels).toContain('endnotes.xml')
    const ct = await zip.file('[Content_Types].xml')!.async('string')
    expect(ct).toContain('/word/endnotes.xml')

    const reparsed = await parseDocx(out)
    expect(reparsed.endnotes).toMatchObject([{ id: '2', text: '\u5c3e\u6ce8\u5185\u5bb9' }])
    expect(reparsed.blocks[0].runs).toEqual([
      { text: '正文' },
      {
        text: '1',
        noteRef: { kind: 'endnote', id: '2' },
        rawRPr: '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>',
      },
    ])
  })
})

describe('a note whose mark stands twice', () => {
  const WORD_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  const mark = (id: number, kind = 'footnote') => `<w:r><w:${kind}Reference w:id="${id}"/></w:r>`
  const para = (text: string, marks = '') => `<w:p><w:r><w:t>${text}</w:t></w:r>${marks}</w:p>`
  const entry = (id: number, text: string, kind = 'footnote') =>
    `<w:${kind} w:id="${id}"><w:p><w:r><w:${kind}Ref/></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:${kind}>`

  async function open(bodyXml: string, kind: 'footnote' | 'endnote' = 'footnote') {
    const type = `officeDocument/2006/relationships/${kind}s`
    const bytes = await buildDocx({
      bodyXml,
      extraRels: `<Relationship Id="rId40" Type="http://schemas.openxmlformats.org/${type}" Target="${kind}s.xml"/>`,
      extraParts: [
        {
          path: `word/${kind}s.xml`,
          xml: `${XML_DECL}<w:${kind}s ${WORD_NS}>${entry(2, 'first', kind)}${entry(5, 'second', kind)}</w:${kind}s>`,
          contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml`,
        },
      ],
    })
    return parseDocx(bytes)
  }

  async function saved(bytes: Uint8Array, kind = 'footnote') {
    const zip = await JSZip.loadAsync(bytes)
    const documentXml = await zip.file('word/document.xml')!.async('string')
    const notesXml = await zip.file(`word/${kind}s.xml`)!.async('string')
    const marks = [...documentXml.matchAll(new RegExp(`${kind}Reference [^>]*w:id="(\\d+)"`, 'g'))]
    return { documentXml, notesXml, ids: marks.map((m) => m[1]) }
  }

  it.each(['footnote', 'endnote'] as const)('gives a copied %s mark its own note', async (kind) => {
    const doc = await open(para('A', mark(2, kind) + mark(5, kind)) + para('B'), kind)
    const copy: SaveBlock = {
      kind: 'generated',
      block: { type: 'paragraph', runs: doc.blocks[0].runs ?? [] },
    }
    const out = await saveDocx(doc, [copy, ...originalOrder(doc)])
    const { documentXml, notesXml, ids } = await saved(out, kind)
    // the untouched paragraph keeps its bytes, so the copy above it is the one that changes
    expect(ids).toEqual(['6', '7', '2', '5'])
    expect(documentXml).toContain(para('A', mark(2, kind) + mark(5, kind)))
    for (const [id, text] of [
      [2, 'first'],
      [5, 'second'],
      [6, 'first'],
      [7, 'second'],
    ] as const) {
      expect(notesXml).toContain(entry(id, text, kind))
    }
  })

  it('splits the marks of a paragraph moved under Track Changes', async () => {
    const doc = await open(para('A', mark(2)) + para('B'))
    const moved = (kind: 'del' | 'ins'): SaveBlock => ({
      kind: 'generated',
      block: { type: 'paragraph', runs: doc.blocks[0].runs ?? [] },
      revision: { kind, author: 'A', date: '2026-01-01T00:00:00Z' },
    })
    const out = await saveDocx(doc, [moved('del'), originalOrder(doc)[1], moved('ins')])
    const { documentXml, ids } = await saved(out)
    expect(documentXml).toMatch(/<w:del [\s\S]*w:id="2"[\s\S]*<w:ins [\s\S]*w:id="6"/)
    expect(ids).toEqual(['2', '6'])
    expect((await parseDocx(out)).footnotes.map((n) => [n.id, n.text])).toEqual([
      ['2', 'first'],
      ['5', 'second'],
      ['6', 'first'],
    ])
  })

  it('copies the note as the save leaves it', async () => {
    const doc = await open(para('A', mark(2)))
    const footnotes = doc.footnotes.map((n) => (n.id === '2' ? { ...n, text: 'edited' } : n))
    const [block] = originalOrder(doc)
    const { ids, notesXml } = await saved(await saveDocx(doc, [block, block], { footnotes }))
    expect(ids).toEqual(['2', '6'])
    expect(parseNotesXml(notesXml, 'footnote').map((n) => [n.id, n.text])).toEqual([
      ['2', 'edited'],
      ['5', 'second'],
      ['6', 'edited'],
    ])
  })

  it('takes no id that a separator or a mark without a note has', () => {
    const separator = '<w:footnote w:type="separator" w:id="8"><w:p/></w:footnote>'
    const notesXml = `<w:footnotes ${WORD_NS}>${entry(2, 'first')}${separator}</w:footnotes>`
    const parts = [para('A', mark(2)), para('B', mark(9)), para('A', mark(2))]
    const out = splitSharedNotes('footnote', parts, parts.slice(0, 2).join(''), notesXml)
    expect(parts).toEqual([para('A', mark(2)), para('B', mark(9)), para('A', mark(10))])
    expect(out).toContain(entry(10, 'first'))
  })

  it('leaves the marks alone that the file already holds twice', async () => {
    const doc = await open(para('A', mark(2)) + para('B', mark(2)) + para('C'))
    const added: SaveBlock = {
      kind: 'generated',
      block: { type: 'paragraph', runs: [{ text: 'D' }] },
    }
    const { ids, notesXml } = await saved(await saveDocx(doc, [...originalOrder(doc), added]))
    expect(ids).toEqual(['2', '2'])
    expect(notesXml).toBe((await saved(doc.internal.originalBytes)).notesXml)
  })
})

describe('index entries (XE)', () => {
  const XE_P =
    '<w:p><w:r><w:t>人工智能是研究热点</w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> XE "人工智能" </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
    '<w:r><w:t>,继续。</w:t></w:r></w:p>'

  it('keeps XE-only field paragraphs editable and parses the term', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: XE_P }))
    const p = doc.blocks[0]
    expect(p.type).toBe('paragraph')
    expect(p.runs).toEqual([
      { text: '人工智能是研究热点' },
      { text: '', xeTerm: '人工智能' },
      { text: ',继续。' },
    ])
  })

  it('regenerates the XE field when the paragraph is edited', async () => {
    const bytes = await buildDocx({ bodyXml: XE_P })
    const doc = await parseDocx(bytes)
    const out = await saveDocx(doc, [
      {
        kind: 'generated',
        block: {
          type: 'paragraph',
          runs: [{ text: '改过的文本' }, { text: '', xeTerm: '人工智能' }],
        },
      },
    ])
    const reparsed = await parseDocx(out)
    expect(reparsed.blocks[0].runs).toEqual([
      { text: '改过的文本' },
      { text: '', xeTerm: '人工智能' },
    ])
  })

  it('PAGE field paragraphs collapse into an editable inline field (no longer whole-paragraph protected)', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>' +
          '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
      }),
    )
    expect(doc.blocks[0].type).toBe('paragraph')
    expect(doc.blocks[0].runs?.[0]?.instrField).toBe('PAGE')
  })

  it('generateIndexFieldXml sorts, dedupes and wraps in one INDEX field, dirty for want of pages', () => {
    const paras = generateIndexFieldXml(['术语B', '术语A', '术语A'])
    expect(paras).toHaveLength(2)
    expect(paras[0]).toContain('fldCharType="begin" w:dirty="true"')
    expect(paras[0]).toContain('INDEX')
    expect(paras[0]).toContain('术语A')
    expect(paras[1]).toContain('术语B')
    expect(paras[1]).toContain('fldCharType="end"')
  })
})

describe('captions', () => {
  it('generateCaptionXml emits a SEQ field with its number as the result, unmarked', () => {
    const xml = generateCaptionXml('图', 3, '系统架构')
    expect(xml).toContain(' SEQ 图 \\* ARABIC ')
    expect(xml).not.toContain('w:dirty')
    expect(xml).toContain('<w:t>3</w:t>')
    // a number that is only a guess is left for Word to renumber
    expect(generateCaptionXml('Figure', 3, '', { dirty: true })).toContain(
      '<w:fldChar w:fldCharType="begin" w:dirty="true"/>',
    )
    expect(xml).toContain('系统架构')
  })

  it('caption paragraphs parse as protected SEQ field blocks with visible text', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: generateCaptionXml('图', 1, '测试') }))
    const p = doc.blocks[0]
    expect(p.type).toBe('passthrough')
    expect(p.fieldDisplay).toEqual({
      kind: 'text',
      left: '图 1 测试',
      szHalfPoints: 18,
      align: 'center',
      runs: [{ text: '图 1 测试', color: '44546A', sizeHalfPoints: 18 }],
      spaceBeforeTwips: 80,
      spaceAfterTwips: 200,
    })
  })
})

describe('rich-text footnote display runs', () => {
  it('parses bold/italic/color/size runs; plain-text footnotes resolve to bare runs', async () => {
    const footnotesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:id="1"><w:p>' +
      '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>' +
      '<w:r><w:t xml:space="preserve"> 见</w:t></w:r>' +
      '<w:r><w:rPr><w:b/><w:color w:val="c00000"/></w:rPr><w:t>重要文献</w:t></w:r>' +
      '<w:r><w:rPr><w:i/><w:sz w:val="16"/></w:rPr><w:t>(斜体小字)</w:t></w:r>' +
      '</w:p></w:footnote>' +
      '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>纯文本</w:t></w:r></w:p></w:footnote>' +
      '</w:footnotes>'
    const { parseNotesXml } = await import('../src/notes')
    const { standaloneNoteParagraphReader } = await import('../src/parse')
    const notes = parseNotesXml(footnotesXml, 'footnote', standaloneNoteParagraphReader())
    expect(notes).toHaveLength(2)
    const rich = notes[0]
    expect(rich.richParas?.[0]).toEqual([
      { text: '见' },
      { text: '重要文献', bold: true, color: 'C00000' },
      { text: '(斜体小字)', italic: true, sizeHalfPoints: 16 },
    ])
    expect(notes[1].richParas).toEqual([[{ text: '\u7eaf\u6587\u672c' }]])
    expect(notes[1].text).toBe('纯文本')
  })

  it('recovers the direct Latin font of a run (w:ascii only, a lone w:hAnsi inherits); font alone makes the note rich', async () => {
    const footnotesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:id="1"><w:p>' +
      '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="18"/></w:rPr><w:footnoteRef/></w:r>' +
      '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> Source ANSD</w:t></w:r>' +
      '<w:r><w:rPr><w:rFonts w:hAnsi="Garamond" w:eastAsia="MS Mincho"/></w:rPr><w:t>, 2023</w:t></w:r>' +
      '</w:p></w:footnote>' +
      '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr><w:t>font only</w:t></w:r></w:p></w:footnote>' +
      '</w:footnotes>'
    const { parseNotesXml } = await import('../src/notes')
    const { standaloneNoteParagraphReader } = await import('../src/parse')
    const notes = parseNotesXml(footnotesXml, 'footnote', standaloneNoteParagraphReader())
    expect(notes[0].richParas?.[0]).toEqual([
      { text: 'Source ANSD', sizeHalfPoints: 18, fontAscii: 'Times New Roman' },
      { text: ', 2023' },
    ])
    expect(notes[1].richParas?.[0]).toEqual([{ text: 'font only', fontAscii: 'Arial' }])
  })

  it('does not bold runs whose b/i carry off, uppercase, or single-quoted falsy vals', async () => {
    const footnotesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:id="1"><w:p>' +
      '<w:r><w:rPr><w:b w:val="off"/></w:rPr><w:t>plain1</w:t></w:r>' +
      '<w:r><w:rPr><w:b w:val="OFF"/></w:rPr><w:t>plain2</w:t></w:r>' +
      `<w:r><w:rPr><w:b w:val='false'/></w:rPr><w:t>plain3</w:t></w:r>` +
      '<w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r>' +
      '</w:p></w:footnote>' +
      '</w:footnotes>'
    const { parseNotesXml } = await import('../src/notes')
    const { standaloneNoteParagraphReader } = await import('../src/parse')
    const notes = parseNotesXml(footnotesXml, 'footnote', standaloneNoteParagraphReader())
    expect(notes[0].richParas?.[0]).toEqual([
      { text: 'plain1' },
      { text: 'plain2' },
      { text: 'plain3' },
      { text: 'bold', bold: true },
    ])
  })

  it('flags notes without a self-reference mark run (Word renders those entries numberless)', async () => {
    const endnotesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>' +
      '<w:endnote w:id="1"><w:p><w:pPr><w:pStyle w:val="ad"/></w:pPr></w:p></w:endnote>' +
      '<w:endnote w:id="2"><w:p><w:r><w:t>text without ref mark</w:t></w:r></w:p></w:endnote>' +
      '<w:endnote w:id="3"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t>normal</w:t></w:r></w:p></w:endnote>' +
      '</w:endnotes>'
    const { parseNotesXml } = await import('../src/notes')
    const { standaloneNoteParagraphReader } = await import('../src/parse')
    const notes = parseNotesXml(endnotesXml, 'endnote', standaloneNoteParagraphReader())
    expect(notes.map((n) => n.noRefMark)).toEqual([true, true, undefined])
  })

  it('recognises the spaced / paired ref-mark forms other producers write', async () => {
    // Open XML SDK & .NET XmlWriter emit "<w:footnoteRef />"; some writers pair the tag.
    const footnotesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef /></w:r><w:r><w:t>spaced</w:t></w:r></w:p></w:footnote>' +
      '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef></w:footnoteRef></w:r><w:r><w:t>paired</w:t></w:r></w:p></w:footnote>' +
      '<w:footnote w:id="3"><w:p><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t>only a cross-ref</w:t></w:r></w:p></w:footnote>' +
      '</w:footnotes>'
    const { parseNotesXml } = await import('../src/notes')
    const { standaloneNoteParagraphReader } = await import('../src/parse')
    const notes = parseNotesXml(footnotesXml, 'footnote', standaloneNoteParagraphReader())
    expect(notes.map((n) => n.noRefMark)).toEqual([undefined, undefined, true])
    // the ref-mark run is still dropped from the display text
    expect(notes.map((n) => n.text)).toEqual(['spaced', 'paired', 'only a cross-ref'])
  })

  it('keeps a spaced self-closing <w:p/> as its own (empty) paragraph', () => {
    // the same producers write an empty note paragraph as <w:p w:rsidR="..."/>
    const footnotesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:id="1">' +
      '<w:p w:rsidR="00AB1234" w:rsidRDefault="00AB1234"/>' +
      '<w:p><w:r><w:footnoteRef/></w:r>' +
      '<w:r><w:rPr><w:b/></w:rPr><w:t>bold tail</w:t></w:r></w:p>' +
      '</w:footnote>' +
      '</w:footnotes>'
    const notes = parseNotesXml(footnotesXml, 'footnote', standaloneNoteParagraphReader())
    expect(notes[0].richParas).toEqual([[], [{ text: 'bold tail', bold: true }]])
  })

  it('serializes richParas runs with size/font formatting for fresh notes (P17)', async () => {
    const { buildNotesXml, parseNotesXml } = await import('../src/notes')
    const xml = buildNotesXml(
      'footnote',
      [
        {
          id: '201',
          text: 'small note tail',
          richParas: [
            [
              { text: 'small note', sizeHalfPoints: 16, fontAscii: 'Arial', bold: true },
              { text: ' tail', sizeHalfPoints: 16, color: '1F4E79' },
            ],
          ],
        },
      ],
      null,
    )
    expect(xml).toContain('<w:sz w:val="16"/>')
    expect(xml).toContain('w:ascii="Arial"')
    expect(xml).toContain('<w:b/>')
    expect(xml).toContain('<w:color w:val="1F4E79"/>')
    // the self-reference mark + spacer shrink to the note's own size
    expect(xml).toContain('<w:vertAlign w:val="superscript"/><w:sz w:val="16"/>')
    // rich rebuilds pin single spacing so template docDefaults cannot inflate the area
    expect(xml).toContain('<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>')
    const notes = parseNotesXml(xml, 'footnote', standaloneNoteParagraphReader())
    expect(notes[0]!.text).toBe('small note tail')
    expect(notes[0]!.richParas?.[0]).toEqual([
      { text: 'small note', bold: true, sizeHalfPoints: 16, fontAscii: 'Arial' },
      { text: ' tail', color: '1F4E79', sizeHalfPoints: 16 },
    ])
  })

  it('decodes numeric char refs in note display text like the body path does', async () => {
    const footnotesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>' +
      '<w:r><w:t>A &#8212; B</w:t></w:r></w:p></w:footnote>' +
      '</w:footnotes>'
    const { parseNotesXml } = await import('../src/notes')
    const { standaloneNoteParagraphReader } = await import('../src/parse')
    const notes = parseNotesXml(footnotesXml, 'footnote', standaloneNoteParagraphReader())
    expect(notes).toHaveLength(1)
    expect(notes[0]!.text).toBe('A — B')
  })
})

describe('separator paragraph', () => {
  const part = (sep: string) =>
    XML_DECL +
    '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    `<w:footnote w:type="separator" w:id="-1"><w:p>${sep}<w:r><w:separator/></w:r></w:p></w:footnote>` +
    '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:before="900"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
    '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>note</w:t></w:r></w:p></w:footnote>' +
    '</w:footnotes>'

  it('reads the separator entry\u2019s own paragraph spacing, not the continuation separator\u2019s', () => {
    const sep = parseNoteSeparator(
      part('<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'),
      'footnote',
      standaloneNoteParagraphReader(),
    )
    expect(sep?.spacing).toMatchObject({ afterTwips: 0, lineRule: 'auto', lineRawTwips: 240 })
    expect(sep?.styleId).toBeUndefined()
  })

  it('a bare separator paragraph resolves through the defaults like any note paragraph', () => {
    const sep = parseNoteSeparator(part(''), 'footnote', standaloneNoteParagraphReader())
    expect(sep).toBeDefined()
    expect(sep?.spacing?.lineRawTwips).toBeUndefined()
  })

  it('does not read a self-closing separator entry as the opener of the next entry', () => {
    const xml =
      XML_DECL +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:type="separator" w:id="-1"/>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:before="900"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
      '</w:footnotes>'
    expect(parseNoteSeparator(xml, 'footnote', standaloneNoteParagraphReader())).toBeUndefined()
  })

  it('is absent when the part has no separator entry', () => {
    const xml =
      XML_DECL +
      '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>note</w:t></w:r></w:p></w:footnote>' +
      '</w:footnotes>'
    expect(parseNoteSeparator(xml, 'footnote', standaloneNoteParagraphReader())).toBeUndefined()
  })
})

describe('a note whose number sits inside its text', () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  const ref = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
  const note = (pPr: string, body: string) =>
    `<w:footnotes ${W}><w:footnote w:id="2"><w:p><w:pPr>${pPr}</w:pPr>${body}</w:p></w:footnote></w:footnotes>`
  const bracketed =
    `<w:r>${ref}<w:t>(</w:t></w:r><w:r>${ref}<w:footnoteRef/></w:r>` +
    `<w:r>${ref}<w:t>)</w:t></w:r><w:r><w:t xml:space="preserve"> text</w:t></w:r>`

  it('keeps the number between its brackets and the brackets superscript', () => {
    const [parsed] = parseNotesXml(
      note('<w:bidi/>', bracketed),
      'footnote',
      standaloneNoteParagraphReader(),
    )
    expect(parsed.bidi).toBe(true)
    expect(parsed.richParas?.[0]).toEqual([
      { text: '(', vertAlign: 'superscript' },
      { text: '', refMark: true },
      { text: ')', vertAlign: 'superscript' },
      { text: ' text' },
    ])
  })

  it('leaves a note that opens with its number as it was', () => {
    const [parsed] = parseNotesXml(
      note('', `<w:r>${ref}<w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> text</w:t></w:r>`),
      'footnote',
      standaloneNoteParagraphReader(),
    )
    expect(parsed.bidi).toBeUndefined()
    expect(parsed.richParas?.[0]).toEqual([{ text: 'text' }])
  })
})

describe('the paragraph formats of a note', () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  const read = (paras: string) =>
    parseNotesXml(
      `<w:footnotes ${W}><w:footnote w:id="2">${paras}</w:footnote></w:footnotes>`,
      'footnote',
      standaloneNoteParagraphReader(),
    )[0]
  const ref = '<w:r><w:footnoteRef/></w:r>'
  const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`

  it('reads alignment, indents and the line rules of each paragraph', () => {
    const note = read(
      '<w:p><w:pPr><w:widowControl w:val="0"/><w:ind w:firstLine="720"/><w:jc w:val="both"/></w:pPr>' +
        `${ref}${text(' one')}</w:p>` +
        `<w:p><w:pPr><w:keepLines/><w:ind w:left="360"/></w:pPr>${text('two')}</w:p>`,
    )
    expect(note.paraFormats).toEqual([
      { align: 'justify', indentFirstLineTwips: 720, widowControl: false },
      { indentLeftTwips: 360, keepLines: true },
    ])
  })

  it('carries none where every paragraph has the defaults', () => {
    expect(read(`<w:p>${ref}${text(' one')}</w:p>`).paraFormats).toBeUndefined()
  })

  it('keeps the space after the number only where it is not a single one', () => {
    expect(read(`<w:p>${ref}${text(' one')}</w:p>`).markGap).toBeUndefined()
    expect(read(`<w:p>${ref}${text('  one')}</w:p>`).markGap).toBe('  ')
    expect(read(`<w:p>${ref}${text('one')}</w:p>`).markGap).toBe('')
  })
})
