import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { compareDocuments, parseDocx, type CompareOptions } from '../src/index'
import { withoutSectionBreaks } from '../src/compare'
import {
  applyTrackedChangesXml,
  countTrackedChangesXml,
  liveTextOfDeletedBlock,
} from '../src/revision-xml'
import { buildDocx, wrappedToc } from './helpers/build-docx'

/** the paragraph both documents share, unchanged */
const UNCHANGED_P = '<w:p><w:r><w:t>Hello world</w:t></w:r></w:p>'
/** the paragraph the revised document edited in the middle */
const CHANGED_P = '<w:p><w:r><w:t>The quick brown fox jumps.</w:t></w:r></w:p>'
const CHANGED_EDITED_P = '<w:p><w:r><w:t>The quick red fox jumps.</w:t></w:r></w:p>'
/** a paragraph only the original has */
const REMOVED_P = '<w:p><w:r><w:t>This paragraph was removed entirely.</w:t></w:r></w:p>'
/** a paragraph only the revised document has */
const ADDED_P = '<w:p><w:r><w:t>A brand new paragraph appears here.</w:t></w:r></w:p>'

const ORIGINAL_BODY = UNCHANGED_P + CHANGED_P + REMOVED_P
const REVISED_BODY = UNCHANGED_P + CHANGED_EDITED_P + ADDED_P

const AUTHOR = 'Opposing Counsel'
const DATE = '2026-10-16T00:00:00Z'

async function documentXml(bytes: Uint8Array): Promise<string> {
  const zip = await JSZip.loadAsync(bytes)
  return zip.file('word/document.xml')!.async('string')
}

/** the first tag that closes something other than what is open, or what stays open at the end */
function unbalancedTag(xml: string): string | null {
  const open: string[] = []
  for (const m of xml.matchAll(/<(\/?)([\w:]+)(?:\s[^<>]*?)?(\/?)>/g)) {
    if (m[3]) continue
    if (!m[1]) open.push(m[2]!)
    else if (open.pop() !== m[2]) return m[0]
  }
  return open.length > 0 ? open[open.length - 1]! : null
}

/** the revision ids on the w:ins / w:del elements of a document */
function revisionIds(xml: string): string[] {
  return [...xml.matchAll(/<w:(?:ins|del)\b[^>]*\bw:id="(\d+)"/g)].map((m) => m[1]!)
}

async function compare(
  originalBody: string,
  revisedBody: string,
  options: CompareOptions = {},
): Promise<{
  xml: string
  bytes: Uint8Array
  summary: Awaited<ReturnType<typeof compareDocuments>>['summary']
}> {
  const original = await parseDocx(await buildDocx({ bodyXml: originalBody }))
  const revised = await parseDocx(await buildDocx({ bodyXml: revisedBody }))
  const result = await compareDocuments(original, revised, {
    author: AUTHOR,
    date: DATE,
    ...options,
  })
  return { xml: await documentXml(result.bytes), bytes: result.bytes, summary: result.summary }
}

describe('document comparison (tracked changes)', () => {
  it('marks an inserted paragraph as a tracked insertion', async () => {
    const { xml, summary } = await compare(UNCHANGED_P, UNCHANGED_P + ADDED_P)
    expect(xml).toContain(`<w:ins w:id="`)
    expect(xml).toContain(`w:author="${AUTHOR}"`)
    expect(xml).toContain(`w:date="${DATE}"`)
    expect(xml).toContain('A brand new paragraph appears here.')
    expect(summary.insertedParagraphs).toBe(1)
    expect(summary.deletedParagraphs).toBe(0)
    expect(summary.changedParagraphs).toBe(0)
  })

  it('marks a wholly inserted paragraph on the runs and the paragraph mark, not a body wrapper', async () => {
    const { xml, summary } = await compare(UNCHANGED_P, UNCHANGED_P + ADDED_P)
    // w:ins/w:del are not resolved as tracked changes around a w:p — Word's
    // Compare marks the paragraph mark instead (w:pPr/w:rPr)
    expect(xml).not.toMatch(/<w:ins\b[^>]*>\s*<w:p[\s/>]/)
    expect(xml).toContain('<w:pPr><w:rPr><w:ins ')
    expect(xml).toMatch(new RegExp(`<w:ins w:id="\\d+" w:author="${AUTHOR}" w:date="${DATE}"/>`))
    // the text runs still carry their own insertion
    expect(xml).toMatch(/<w:ins\b[^>]*>\s*<w:r>\s*<w:t(?:\s[^>]*)?>A brand new paragraph/)
    expect(summary.insertedParagraphs).toBe(1)
  })

  it('marks a wholly deleted paragraph on the runs and the paragraph mark, not a body wrapper', async () => {
    const { xml, summary } = await compare(UNCHANGED_P + REMOVED_P, UNCHANGED_P)
    expect(xml).not.toMatch(/<w:del\b[^>]*>\s*<w:p[\s/>]/)
    expect(xml).toContain('<w:pPr><w:rPr><w:del ')
    expect(xml).toContain('<w:delText')
    expect(summary.deletedParagraphs).toBe(1)
  })

  it('a table whose shape changed keeps the block-level wrapper (the shape Word writes for tables)', async () => {
    const row = (text: string) =>
      `<w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr>`
    const table = (rows: string) =>
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`
    const { xml } = await compare(
      UNCHANGED_P + table(row('old cell')),
      UNCHANGED_P + table(row('new cell') + row('second row')),
    )
    expect(xml).toMatch(/<w:del\b[^>]*>\s*<w:tbl[\s>]/)
    expect(xml).toMatch(/<w:ins\b[^>]*>\s*<w:tbl[\s>]/)
  })

  it('accepting every change resolves the redline to the revised document, rejecting to the original', async () => {
    const { bytes, summary } = await compare(ORIGINAL_BODY, REVISED_BODY)
    expect(summary.changedParagraphs).toBe(1)
    expect(summary.insertedParagraphs).toBe(1)
    expect(summary.deletedParagraphs).toBe(1)
    const zip = await JSZip.loadAsync(bytes)
    const xml = zip.file('word/document.xml')!.async('string')
    for (const [mode, expected] of [
      ['accept', ['The quick red fox jumps.', 'A brand new paragraph appears here.']],
      ['reject', ['The quick brown fox jumps.', 'This paragraph was removed entirely.']],
    ] as const) {
      const out = applyTrackedChangesXml(await xml, mode)
      expect(out.remaining).toBe(0)
      expect(out.applied).toBeGreaterThan(0)
      const text = [...out.xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)]
        .map((m) => m[1])
        .join('')
      expect(text).toContain(expected[0])
      expect(text).toContain(expected[1])
      expect(text).not.toContain(mode === 'accept' ? 'brown' : 'red')
      expect(text).not.toContain(mode === 'accept' ? 'removed entirely' : 'brand new')
    }
    expect(countTrackedChangesXml(await xml)).toBeGreaterThan(0)
  })

  it('marks a deleted paragraph as a tracked deletion', async () => {
    const { xml, summary } = await compare(UNCHANGED_P + REMOVED_P, UNCHANGED_P)
    expect(xml).toContain(`<w:del w:id="`)
    expect(xml).toContain(`w:author="${AUTHOR}"`)
    expect(xml).toContain('This paragraph was removed entirely.')
    expect(xml).toContain('<w:delText')
    expect(summary.deletedParagraphs).toBe(1)
    expect(summary.insertedParagraphs).toBe(0)
  })

  it('diffs a changed paragraph word by word', async () => {
    const { xml, summary } = await compare(UNCHANGED_P + CHANGED_P, UNCHANGED_P + CHANGED_EDITED_P)
    // the untouched words stay plain, the edited word is deleted and re-inserted
    expect(xml).toContain('The quick ')
    expect(xml).toContain('brown</w:delText>')
    expect(xml).toContain('>red</w:t>')
    expect(xml).toMatch(/<w:del\b[^>]*>.*brown.*<\/w:del>/s)
    expect(xml).toMatch(/<w:ins\b[^>]*>.*red.*<\/w:ins>/s)
    expect(summary.changedParagraphs).toBe(1)
    expect(summary.insertions).toBe(1)
    expect(summary.deletions).toBe(1)
  })

  it('records the author and the date on every revision and keeps the ids unique', async () => {
    const { xml } = await compare(ORIGINAL_BODY, REVISED_BODY)
    const revisions = [...xml.matchAll(/<w:(ins|del)\b[^>]*>/g)].map((m) => m[0]!)
    expect(revisions.length).toBeGreaterThan(0)
    for (const tag of revisions) {
      expect(tag).toContain(`w:author="${AUTHOR}"`)
      expect(tag).toContain(`w:date="${DATE}"`)
    }
    const ids = revisionIds(xml)
    expect(ids.length).toBe(revisions.length)
    expect(new Set(ids).size).toBe(ids.length)
  })

  it('leaves the unchanged paragraphs byte-identical', async () => {
    const revised = await buildDocx({ bodyXml: REVISED_BODY })
    const { xml } = await compare(ORIGINAL_BODY, REVISED_BODY)
    expect(xml).toContain(UNCHANGED_P)
    const original = await parseDocx(revised)
    const untouched = original.blocks.find((b) => b.runs?.[0]?.text === 'Hello world')
    expect(untouched).toBeDefined()
  })

  it('ignores a case-only difference when asked to', async () => {
    const lower = '<w:p><w:r><w:t>the quick brown fox</w:t></w:r></w:p>'
    const upper = '<w:p><w:r><w:t>The quick brown fox</w:t></w:r></w:p>'
    const without = await compare(lower, upper)
    expect(without.summary.changedParagraphs).toBe(1)
    const with_ = await compare(lower, upper, { ignore: ['case'] })
    expect(with_.summary.changedParagraphs).toBe(0)
    expect(with_.xml).not.toContain('<w:ins')
    expect(with_.xml).not.toContain('<w:del')
  })

  it('ignores a whitespace-only difference when asked to', async () => {
    const spaced = '<w:p><w:r><w:t xml:space="preserve">the quick  fox</w:t></w:r></w:p>'
    const tight = '<w:p><w:r><w:t xml:space="preserve">the quick fox</w:t></w:r></w:p>'
    const without = await compare(spaced, tight)
    expect(without.summary.changedParagraphs).toBe(1)
    const with_ = await compare(spaced, tight, { ignore: ['whitespace'] })
    expect(with_.summary.changedParagraphs).toBe(0)
    expect(with_.xml).not.toContain('<w:ins')
    expect(with_.xml).not.toContain('<w:del')
  })

  it('reparses the redline into the revised text plus the revision marks', async () => {
    const original = await parseDocx(await buildDocx({ bodyXml: ORIGINAL_BODY }))
    const revised = await parseDocx(await buildDocx({ bodyXml: REVISED_BODY }))
    const result = await compareDocuments(original, revised, { author: AUTHOR, date: DATE })
    const again = await parseDocx(result.bytes)

    // the text a reader sees is the revised text
    const visible = again.blocks
      .filter((b) => b.runs)
      .map((b) =>
        b
          .runs!.filter((r) => !r.del)
          .map((r) => r.text)
          .join(''),
      )
    expect(visible).toContain('The quick red fox jumps.')
    expect(visible).toContain('A brand new paragraph appears here.')

    // the deleted words come back with their author
    const deleted = again.blocks.flatMap((b) => b.runs ?? []).filter((r) => r.del)
    expect(deleted.map((r) => r.text)).toContain('brown')
    expect(deleted[0]!.del).toMatchObject({ author: AUTHOR, date: DATE })
  })
})

const INLINE_PICTURE =
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
  `<wp:extent cx="914400" cy="914400"/><wp:docPr id="2" name="Picture 2"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture 2"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
  `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`

async function compareWithPictures(
  originalBody: string,
  revisedBody: string,
): Promise<{ xml: string; summary: Awaited<ReturnType<typeof compareDocuments>>['summary'] }> {
  const original = await parseDocx(await buildDocx({ bodyXml: originalBody, withImage: true }))
  const revised = await parseDocx(await buildDocx({ bodyXml: revisedBody, withImage: true }))
  const result = await compareDocuments(original, revised, { author: AUTHOR, date: DATE })
  return { xml: await documentXml(result.bytes), summary: result.summary }
}

describe('document comparison (pictures, pending changes, ids)', () => {
  it('keeps the inline picture of a paragraph whose text changed', async () => {
    const before = `<w:p><w:r><w:t xml:space="preserve">Figure one </w:t></w:r>${INLINE_PICTURE}</w:p>`
    const after = `<w:p><w:r><w:t xml:space="preserve">Figure two </w:t></w:r>${INLINE_PICTURE}</w:p>`
    const { xml, summary } = await compareWithPictures(before, after)
    expect(summary.changedParagraphs).toBe(1)
    expect(xml).toContain('r:embed="rId10"')
    expect(xml).not.toContain('￼')
    expect(xml).toMatch(/<w:del\b[^>]*>[\s\S]*?<w:delText[^>]*>one<\/w:delText>/)
  })

  it('carries a deleted picture of the original as a deleted drawing with its own media part', async () => {
    const pictureP = `<w:p>${INLINE_PICTURE}</w:p>`
    const { xml, summary } = await compareWithPictures(UNCHANGED_P + pictureP, UNCHANGED_P)
    expect(summary.deletedParagraphs).toBe(1)
    expect(xml).toMatch(/<w:del\b[^>]*><w:r><w:drawing>[\s\S]*?r:embed="rId\d+"/)
    expect(xml).not.toContain('aidocs-new-pic')
    expect(xml).not.toContain('[picture]')
  })

  it('names a deleted picture that points at more than its bitmap', async () => {
    const linked = INLINE_PICTURE.replace(
      '<pic:cNvPr id="0" name="Picture 2"/>',
      '<pic:cNvPr id="0" name="Picture 2"><a:hlinkClick r:id="rId10"/></pic:cNvPr>',
    )
    const { xml } = await compareWithPictures(UNCHANGED_P + `<w:p>${linked}</w:p>`, UNCHANGED_P)
    expect(xml).not.toContain('r:embed')
    expect(xml).toContain('[picture]')
  })

  it('marks a picture replaced by a different picture, and keeps an identical one', async () => {
    const second = INLINE_PICTURE.replace('rId10', 'rId11')
    const original = await parseDocx(
      await buildDocx({ bodyXml: UNCHANGED_P + `<w:p>${INLINE_PICTURE}</w:p>`, withImage: true }),
    )
    const revised = await parseDocx(
      await buildDocx({
        bodyXml: UNCHANGED_P + `<w:p>${second}</w:p>`,
        withImage: true,
        extraRels:
          '<Relationship Id="rId11" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/other.png"/>',
        binaryParts: [
          {
            path: 'word/media/other.png',
            base64:
              'iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEklEQVR4nGP4z8DwHwyBNAMDACfkA/0W4kQ3AAAAAElFTkSuQmCC',
            extension: 'png',
            contentType: 'image/png',
          },
        ],
      }),
    )
    const replaced = await compareDocuments(original, revised, { author: AUTHOR, date: DATE })
    expect(replaced.summary.deletedParagraphs).toBe(1)
    expect(replaced.summary.insertedParagraphs).toBe(1)
    const same = await compareWithPictures(
      UNCHANGED_P + `<w:p>${INLINE_PICTURE}</w:p>`,
      UNCHANGED_P + `<w:p>${INLINE_PICTURE}</w:p>`,
    )
    expect(same.summary.unchangedParagraphs).toBe(2)
    expect(same.xml).not.toContain('<w:del ')
  })

  it('compares the documents with their pending changes accepted', async () => {
    const pending =
      '<w:p><w:r><w:t xml:space="preserve">The quick </w:t></w:r>' +
      `<w:del w:id="5" w:author="A" w:date="${DATE}"><w:r><w:delText xml:space="preserve">brown </w:delText></w:r></w:del>` +
      `<w:ins w:id="6" w:author="A" w:date="${DATE}"><w:r><w:t xml:space="preserve">red </w:t></w:r></w:ins>` +
      '<w:r><w:t>fox jumps.</w:t></w:r></w:p>'
    const { summary } = await compare(pending, CHANGED_EDITED_P)
    expect(summary.changedParagraphs).toBe(0)
    expect(summary.unchangedParagraphs).toBe(1)
  })

  it('keeps every revision id unique when a deletion spans several runs', async () => {
    const split =
      '<w:p><w:r><w:t xml:space="preserve">The quick </w:t></w:r>' +
      '<w:r><w:t>br</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">own </w:t></w:r>' +
      '<w:r><w:t>fox jumps.</w:t></w:r></w:p>'
    const { xml } = await compare(split + REMOVED_P, CHANGED_EDITED_P + ADDED_P)
    const ids = revisionIds(xml)
    expect(ids.length).toBeGreaterThan(2)
    expect(new Set(ids).size).toBe(ids.length)
  })

  it('passes an unchanged table through instead of marking it replaced', async () => {
    const table =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const { xml, summary } = await compare(UNCHANGED_P + table, UNCHANGED_P + table)
    expect(summary.unchangedParagraphs).toBe(2)
    expect(summary.deletedParagraphs).toBe(0)
    expect(summary.insertedParagraphs).toBe(0)
    expect(xml).not.toContain('<w:del ')
    expect(xml).not.toContain('<w:ins ')
  })

  it('keeps the content-control shell balanced around changed and deleted paragraphs', async () => {
    const sdt = (second: string) =>
      '<w:sdt><w:sdtPr><w:tag w:val="example:block"/><w:id w:val="7"/></w:sdtPr><w:sdtContent>' +
      '<w:p><w:r><w:t>Caption one</w:t></w:r></w:p>' +
      `<w:p><w:r><w:t>${second}</w:t></w:r></w:p>` +
      '</w:sdtContent></w:sdt>'
    const changed = await compare(
      UNCHANGED_P + sdt('Signature block'),
      UNCHANGED_P + sdt('Signature line'),
    )
    expect(changed.summary.changedParagraphs).toBe(1)
    expect((changed.xml.match(/<w:sdt>/g) ?? []).length).toBe(1)
    expect((changed.xml.match(/<\/w:sdt>/g) ?? []).length).toBe(1)
    expect(changed.xml.indexOf('<w:sdt>')).toBeLessThan(changed.xml.indexOf('<w:del '))
    const removed = await compare(UNCHANGED_P + sdt('Signature block'), UNCHANGED_P)
    expect((removed.xml.match(/<w:sdt>/g) ?? []).length).toBe(1)
    expect((removed.xml.match(/<\/w:sdt>/g) ?? []).length).toBe(1)
    expect(removed.xml).not.toMatch(/<w:del\b[^>]*><w:sdt>/)
    await expect(parseDocx(removed.bytes)).resolves.toBeTruthy()
  })

  it('writes a whole added or removed paragraph that has mark formatting as one element', async () => {
    const styled = (text: string, markRPr: string) =>
      `<w:p><w:pPr><w:jc w:val="center"/>${markRPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
    const { xml } = await compare(
      UNCHANGED_P + styled('This paragraph was removed entirely.', '<w:rPr><w:b/></w:rPr>'),
      UNCHANGED_P +
        styled('A brand new paragraph appears here.', '<w:rPr><w:sz w:val="16"/></w:rPr>') +
        styled('Another new paragraph follows it.', '<w:rPr/>'),
    )
    expect(unbalancedTag(xml)).toBeNull()
    expect(xml).toMatch(/<w:p><w:pPr><w:jc w:val="center"\/><w:rPr><w:del [^>]*\/><w:b\/><\/w:rPr>/)
    expect(xml).toMatch(/<w:p><w:pPr><w:jc w:val="center"\/><w:rPr><w:ins [^>]*\/><w:sz /)
    expect(xml).toMatch(/<w:p><w:pPr><w:jc w:val="center"\/><w:rPr><w:ins [^>]*\/><\/w:rPr>/)
    const accepted = applyTrackedChangesXml(xml, 'accept').xml
    expect(accepted).not.toContain('removed entirely')
    expect(accepted).toContain('Another new paragraph follows it.')
  })

  it('keeps a content control whole when only some of its paragraphs are added or removed', async () => {
    const sdt = (...paragraphs: string[]) =>
      '<w:sdt><w:sdtPr><w:tag w:val="example:block"/><w:id w:val="7"/></w:sdtPr><w:sdtContent>' +
      paragraphs.map((text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`).join('') +
      '</w:sdtContent></w:sdt>'
    const table =
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Fee schedule</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const control =
      '<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>' +
      table +
      '<w:p><w:r><w:t>Notes under the schedule.</w:t></w:r></w:p></w:sdtContent></w:sdt>'
    const cases: Array<[string, string]> = [
      // the control is new and opens on a table
      [UNCHANGED_P, UNCHANGED_P + control],
      // the original's control goes, the paragraph it closed on stays outside one
      [
        sdt('Caption one', 'Signature block') + UNCHANGED_P,
        '<w:p><w:r><w:t>Signature block</w:t></w:r></w:p>' + UNCHANGED_P,
      ],
      // the original's control opened on a table the revised document dropped
      [
        control + UNCHANGED_P,
        '<w:p><w:r><w:t>Notes under the schedule.</w:t></w:r></w:p>' + UNCHANGED_P,
      ],
    ]
    const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
    const wrap = (id: number, inner: string) =>
      `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
    // one block ends an inner control and the outer one, the next opens both again
    const nested = (a: string, b: string, c: string) =>
      wrap(1, para(a) + wrap(2, para(b))) + wrap(3, wrap(4, para(c)) + para('Closing words.'))
    cases.push(
      [UNCHANGED_P, UNCHANGED_P + nested('Scope of work', 'Fees and taxes', 'Term of the deal')],
      [nested('Scope of work', 'Fees and taxes', 'Term of the deal') + UNCHANGED_P, UNCHANGED_P],
      [
        nested('Scope of work', 'Fees and taxes', 'Term of the deal') + UNCHANGED_P,
        para('Fees and taxes') + para('Closing words.') + UNCHANGED_P,
      ],
      [
        para('Fees and taxes') + UNCHANGED_P,
        nested('Scope of work', 'Fees and taxes', 'Term of the deal') + UNCHANGED_P,
      ],
    )
    for (const [original, revised] of cases) {
      const { xml, bytes } = await compare(original, revised)
      expect(unbalancedTag(xml)).toBeNull()
      expect(xml).not.toMatch(/<w:(?:ins|del)\b[^>]*[^/]><w:sdt>/)
      await expect(parseDocx(bytes)).resolves.toBeTruthy()
    }
  })

  it('writes a table only the original has as deleted text, without what names parts of the original', async () => {
    const table =
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Fee schedule</w:t></w:r>' +
      '<w:hyperlink r:id="rId77"><w:r><w:t> online</w:t></w:r></w:hyperlink>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' +
      '</w:p></w:tc></w:tr></w:tbl>'
    const lastOfSection =
      '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId78"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>' +
      '<w:r><w:t>The first section ends with this paragraph.</w:t></w:r></w:p>'
    const { xml, bytes } = await compare(UNCHANGED_P + table + lastOfSection, UNCHANGED_P)
    const removed = /<w:del\b[^>]*>(<w:tbl>[\s\S]*<\/w:tbl>)<\/w:del>/.exec(xml)?.[1] ?? ''
    expect(removed).toContain('<w:delText>Fee schedule</w:delText>')
    expect(removed).toContain('<w:delText> online</w:delText>')
    expect(removed).toContain('<w:delInstrText> PAGE </w:delInstrText>')
    expect(removed).not.toMatch(/<w:(?:t|instrText)[ >]/)
    expect(xml).toContain('The first section ends with this paragraph.')
    expect(xml).not.toContain('rId77')
    expect(xml).not.toContain('rId78')
    const rejected = applyTrackedChangesXml(xml, 'reject').xml
    expect(rejected).toContain('<w:t>Fee schedule</w:t>')
    expect(rejected).toContain('<w:instrText> PAGE </w:instrText>')
    await expect(parseDocx(bytes)).resolves.toBeTruthy()
  })

  it('drops a text box of a removed paragraph whole when the box holds a picture of its own', async () => {
    const picture = '<w:drawing><wp:inline><a:graphic/></wp:inline></w:drawing>'
    const boxed =
      '<w:p><w:r><w:t>Caption beside the box</w:t></w:r><w:r><w:drawing><wp:anchor><a:graphic><wps:wsp><wps:txbx><w:txbxContent>' +
      `<w:p><w:r>${picture}</w:r><w:r><w:t>Inside the box</w:t></w:r></w:p>` +
      '</w:txbxContent></wps:txbx></wps:wsp></a:graphic></wp:anchor></w:drawing></w:r>' +
      `<w:r><w:pict><v:textbox><w:txbxContent><w:p><w:r><w:pict><v:shape/></w:pict></w:r></w:p></w:txbxContent></v:textbox></w:pict></w:r></w:p>`
    const { xml, bytes } = await compare(UNCHANGED_P + boxed, UNCHANGED_P)
    expect(unbalancedTag(xml)).toBeNull()
    expect(xml).toContain('<w:delText>Caption beside the box</w:delText>')
    expect(xml).not.toMatch(/<w:(?:drawing|pict|txbxContent)\b/)
    expect(xml).not.toContain('Inside the box')
    await expect(parseDocx(bytes)).resolves.toBeTruthy()
  })

  it('strikes a removed table of contents run by run, its bookmark links as fields', async () => {
    const entry = (anchor: string, title: string, lead = '', tail = ''): string =>
      `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>${lead}<w:hyperlink w:anchor=${anchor === '_Toc2' ? `'${anchor}'` : `"${anchor}"`} w:history="1">` +
      `<w:r><w:t>${title}</w:t></w:r><w:r><w:tab/></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> PAGEREF ${anchor} \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink>${tail}</w:p>`
    const contents =
      entry(
        '_Toc1',
        'Scope of work',
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>',
      ) + entry('_Toc2', 'Payment terms', '', '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
    const { xml, bytes } = await compare(UNCHANGED_P + contents, UNCHANGED_P)
    expect(unbalancedTag(xml)).toBeNull()
    expect(xml).not.toMatch(/<w:del\b[^>]*><w:p[ >]/)
    expect(xml).not.toContain('<w:hyperlink')
    expect(xml).toContain(
      '<w:delInstrText xml:space="preserve"> HYPERLINK \\l "_Toc1" </w:delInstrText>',
    )
    expect(xml).toContain('<w:delText>Payment terms</w:delText>')
    expect(xml).toContain(
      '<w:delInstrText xml:space="preserve"> HYPERLINK \\l "_Toc2" </w:delInstrText>',
    )
    const live = xml.replace(/<w:del\b[^>]*>[\s\S]*?<\/w:del>/g, '')
    expect(live).not.toMatch(/<w:(?:fldChar|delText|delInstrText|tab)\b/)
    expect((xml.match(/<w:rPr><w:del\b[^>]*\/>/g) ?? []).length).toBe(2)
    await expect(parseDocx(bytes)).resolves.toBeTruthy()
  })

  it.each([1, 2])(
    'marks each deleted TOC entry inside its content control (%i entries)',
    async (size) => {
      const toc = wrappedToc(size)
      const { xml, bytes } = await compare(toc.xml + UNCHANGED_P, UNCHANGED_P)
      expect(xml).toContain(toc.open)
      expect(xml).toContain(toc.close + UNCHANGED_P)
      expect(xml).not.toMatch(/<w:del\b[^>]*>\s*<w:p[ >]/)
      expect(xml.match(/<w:rPr><w:del\b/g)).toHaveLength(size)
      expect(xml).not.toContain('<w:hyperlink')
      for (const mode of ['accept', 'reject'] as const) {
        const resolved = applyTrackedChangesXml(xml, mode)
        expect(resolved.remaining).toBe(0)
        expect(resolved.xml).toContain(UNCHANGED_P)
        for (let i = 0; i < size; i++) {
          expect(resolved.xml.includes(`Entry ${i}`)).toBe(mode === 'reject')
        }
      }
      await expect(parseDocx(bytes)).resolves.toBeTruthy()
    },
  )

  it('marks an added table of contents run by run instead of wrapping its paragraphs', async () => {
    const contents =
      '<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:hyperlink w:anchor="_Toc1"><w:r><w:t>Scope of work</w:t></w:r></w:hyperlink></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:hyperlink w:anchor="_Toc2"><w:r><w:t>Payment terms</w:t></w:r></w:hyperlink>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    const { xml, bytes } = await compare(UNCHANGED_P, UNCHANGED_P + contents)
    expect(unbalancedTag(xml)).toBeNull()
    expect(xml).not.toMatch(/<w:ins\b[^>]*><w:p[ >]/)
    const unmarked = xml.replace(/<w:ins\b[^>]*>[\s\S]*?<\/w:ins>/g, '')
    expect(unmarked).not.toMatch(/<w:(?:fldChar|instrText)[ >]/)
    expect(unmarked).not.toContain('Scope of work')
    expect(xml).toContain('<w:t>Payment terms</w:t>')
    expect((xml.match(/<w:rPr><w:ins\b[^>]*\/>/g) ?? []).length).toBe(2)
    await expect(parseDocx(bytes)).resolves.toBeTruthy()
  })

  it('leaves the comment anchors of a removed paragraph behind with its comments', async () => {
    const commented =
      '<w:p><w:commentRangeStart w:id="4"/><w:r><w:t>Clause under review by counsel.</w:t></w:r>' +
      '<w:commentRangeEnd w:id="4"/><w:r><w:commentReference w:id="4"/></w:r></w:p>' +
      '<w:p><w:commentRangeStart w:id="5"/></w:p>'
    const { xml } = await compare(UNCHANGED_P + commented, UNCHANGED_P)
    expect(xml).toContain('Clause under review by counsel.')
    expect(xml).not.toMatch(/<w:comment(?:Reference|RangeStart|RangeEnd)\b/)
  })

  it('accepts what the original still tracked inside a table that is removed whole', async () => {
    const row = (text: string, mark = ''): string =>
      `<w:tr>${mark ? `<w:trPr>${mark}</w:trPr>` : ''}<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>` +
      `<w:p>${mark ? `<w:del w:id="12" w:author="Reviewer" w:date="${DATE}"><w:r><w:delText>${text}</w:delText></w:r></w:del>` : `<w:r><w:t>${text}</w:t></w:r>`}</w:p></w:tc></w:tr>`
    const table =
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      row('Kept row') +
      row('Row struck earlier', `<w:del w:id="11" w:author="Reviewer" w:date="${DATE}"/>`) +
      '</w:tbl>'
    const { xml, bytes } = await compare(UNCHANGED_P + table + REMOVED_P, UNCHANGED_P)
    const removed = /<w:del\b[^>]*>(<w:tbl>[\s\S]*<\/w:tbl>)<\/w:del>/.exec(xml)?.[1] ?? ''
    expect(removed).toContain('<w:delText>Kept row</w:delText>')
    expect(removed).not.toMatch(/<w:del[ >/]/)
    expect(removed).not.toContain('Row struck earlier')
    await expect(parseDocx(bytes)).resolves.toBeTruthy()
  })

  it('records a removed paragraph on its mark when its properties are an empty element', async () => {
    const bare =
      '<w:p><w:pPr w:rsidR="00A1"/><w:r><w:t>Signature block</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t> of the tenant</w:t></w:r></w:p>'
    const { xml } = await compare(UNCHANGED_P + bare, UNCHANGED_P)
    expect(xml).toMatch(/<w:pPr><w:rPr><w:del\b[^>]*\/><\/w:rPr><\/w:pPr>/)
    expect(xml).not.toMatch(/<w:r\b[^>]*><w:rPr><w:del\b/)
  })

  it('drops a section break of the original whole when it carries a tracked section change', async () => {
    const lastOfSection =
      '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId78"/><w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:sectPrChange w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:sectPrChange>' +
      '</w:sectPr></w:pPr><w:r><w:t>The first section ends with this paragraph.</w:t></w:r></w:p>'
    const { xml, bytes } = await compare(UNCHANGED_P + lastOfSection, UNCHANGED_P)
    expect(unbalancedTag(xml)).toBeNull()
    expect(xml).not.toContain('sectPrChange')
    expect(xml).not.toContain('rId78')
    expect(xml).toContain('The first section ends with this paragraph.')
    await expect(parseDocx(bytes)).resolves.toBeTruthy()
  })

  it('strips nested, empty and repeated section breaks and nothing else', () => {
    const inner =
      '<w:sectPr><w:pgSz w:w="1"/><w:sectPrChange w:id="1"><w:sectPr/></w:sectPrChange></w:sectPr>'
    expect(withoutSectionBreaks(`<w:pPr><w:jc w:val="left"/>${inner}</w:pPr>`)).toBe(
      '<w:pPr><w:jc w:val="left"/></w:pPr>',
    )
    expect(withoutSectionBreaks(`a<w:sectPr/>b${inner}c${inner}d`)).toBe('abcd')
    expect(withoutSectionBreaks('<w:sectPrChange w:id="1"/>')).toBe('<w:sectPrChange w:id="1"/>')
  })

  it('anchors on unique paragraphs so repeated separators do not pair across sections', async () => {
    const sep = '<w:p><w:r><w:t>---</w:t></w:r></w:p>'
    const a = '<w:p><w:r><w:t>Section A text.</w:t></w:r></w:p>'
    const b = '<w:p><w:r><w:t>Section B text.</w:t></w:r></w:p>'
    const { summary } = await compare(a + sep + b + sep, sep + a + sep + b + sep)
    expect(summary.unchangedParagraphs).toBe(4)
    expect(summary.insertedParagraphs).toBe(1)
    expect(summary.deletedParagraphs).toBe(0)
  })

  it('pairs unanchored edited paragraphs in region alignment and leaves dissimilar ones separate', async () => {
    const p1Old =
      '<w:p><w:r><w:t>Clause one sets the initial delivery schedule for the spring quarter.</w:t></w:r></w:p>'
    const p1New =
      '<w:p><w:r><w:t>Clause   ONE sets the revised delivery schedule for the spring quarter.</w:t></w:r></w:p>'
    const p2Old =
      '<w:p><w:r><w:t>Entirely unrelated legacy appendix note removed.</w:t></w:r></w:p>'
    const p2New = '<w:p><w:r><w:t>Brand new billing contact address added below.</w:t></w:r></w:p>'
    const { bytes, summary } = await compare(p1Old + p2Old, p2New + p1New, {
      ignore: ['case', 'whitespace'],
    })
    expect(summary.changedParagraphs).toBe(1)
    expect(summary.deletedParagraphs).toBe(1)
    expect(summary.insertedParagraphs).toBe(1)
    await expect(parseDocx(bytes)).resolves.toBeTruthy()
  })
})

describe('a block deleted whole, read as live text', () => {
  it('turns its deleted text into text and leaves a deletion recorded inside it alone', () => {
    const inner =
      '<w:del w:id="4" w:author="Abe"><w:r><w:delText>struck before</w:delText></w:r></w:del>'
    const block =
      '<w:p><w:pPr><w:rPr><w:del w:id="5" w:author="Abe"/></w:rPr></w:pPr>' +
      '<w:r><w:delText xml:space="preserve">kept </w:delText></w:r>' +
      inner +
      '<w:r><w:delInstrText> PAGE </w:delInstrText></w:r><w:r><w:delText/></w:r></w:p>'
    expect(liveTextOfDeletedBlock(block)).toBe(
      '<w:p><w:pPr><w:rPr><w:del w:id="5" w:author="Abe"/></w:rPr></w:pPr>' +
        '<w:r><w:t xml:space="preserve">kept </w:t></w:r>' +
        inner +
        '<w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:t/></w:r></w:p>',
    )
  })
})
