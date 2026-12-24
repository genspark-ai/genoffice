import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { buildDocx } from '../../docx-engine/tests/helpers/build-docx'
import { run, tempDir } from './helpers'

/**
 * The last byte-confinement gaps from genoffice#524: an edit must not rewrite
 * paragraphs it did not target, and the attributes a regenerated revision
 * element carries must survive the round trip.
 *
 * - <w:proofErr> markers (Word's grammar/spell ranges) used to be dropped when
 *   an untouched heading was regenerated.
 * - w16du:dateUtc on w:ins / w:del used to be lost whenever the revision was
 *   re-emitted, even when the edit that regenerated it was elsewhere.
 */

const W16DU = 'xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du"'
const AT = 'w:author="Author A" w:date="2026-01-01T10:00:00Z" w16du:dateUtc="2026-01-01T10:00:00Z"'

const BODY =
  '<w:p><w:r><w:t>Edit target paragraph with plain text to replace.</w:t></w:r></w:p>' +
  '<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr>' +
  '<w:proofErr w:type="gramStart"/>' +
  '<w:r><w:rPr><w:rStyle w:val="NormalTextRun"/></w:rPr><w:t>Heading</w:t></w:r>' +
  '<w:proofErr w:type="gramEnd"/>' +
  '<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>' +
  '<w:p>' +
  `<w:ins w:id="501" ${AT}><w:r><w:t xml:space="preserve">Inserted sentence. </w:t></w:r></w:ins>` +
  '<w:del w:id="502" w:author="Author B" w:date="2026-01-01T11:00:00Z" ' +
  'w16du:dateUtc="2026-01-01T11:00:00Z"><w:r><w:delText xml:space="preserve">' +
  'Deleted middle. </w:delText></w:r></w:del></w:p>'

async function documentXml(path: string): Promise<string> {
  const zip = await JSZip.loadAsync(readFileSync(path))
  return zip.file('word/document.xml')!.async('string')
}

/** the <w:p>…</w:p> element containing the first occurrence of needle */
function paragraphWith(xml: string, needle: string): string {
  const at = xml.indexOf(needle)
  if (at < 0) return ''
  let start = -1
  for (const match of xml.matchAll(/<w:p[\s>]/g)) {
    if ((match.index ?? -1) > at) break
    start = match.index ?? -1
  }
  const end = xml.indexOf('</w:p>', at)
  return start >= 0 && end >= 0 ? xml.slice(start, end + '</w:p>'.length) : ''
}

async function makeDocx(dir: string): Promise<string> {
  const path = join(dir, 'in.docx')
  writeFileSync(path, await buildDocx({ bodyXml: BODY, docRootExtraAttrs: W16DU }))
  return path
}

async function applyOps(dir: string, input: string, ops: unknown[], name: string): Promise<string> {
  const opsPath = join(dir, `${name}.json`)
  const out = join(dir, `${name}.docx`)
  writeFileSync(opsPath, JSON.stringify(ops))
  const result = await run(['docs', 'apply', input, '--ops', opsPath, '--out', out, '--json'])
  expect(result.code, result.stderr).toBe(0)
  return out
}

it('keeps an untouched paragraph with <w:proofErr> byte-identical', async () => {
  const dir = tempDir()
  const input = await makeDocx(dir)
  const out = await applyOps(
    dir,
    input,
    [{ op: 'findReplace', find: 'plain text', replace: 'PLAIN TEXT' }],
    'fr',
  )

  const before = await documentXml(input)
  const after = await documentXml(out)
  const headingBefore = paragraphWith(before, 'Heading')
  const headingAfter = paragraphWith(after, 'Heading')
  expect(headingBefore).not.toBe('')
  expect(headingAfter).toBe(headingBefore)
  expect((after.match(/<w:proofErr\b/g) ?? []).length).toBe(2)
  expect(after).toContain('PLAIN TEXT')
})

it('keeps w16du:dateUtc on an untouched tracked paragraph and on a regenerated one', async () => {
  const dir = tempDir()
  const input = await makeDocx(dir)

  // the edit lands elsewhere: the tracked paragraph is copied through verbatim
  const out = await applyOps(
    dir,
    input,
    [{ op: 'findReplace', find: 'plain text', replace: 'PLAIN TEXT' }],
    'fr-elsewhere',
  )
  const before = await documentXml(input)
  const after = await documentXml(out)
  expect(paragraphWith(after, 'Inserted sentence')).toBe(paragraphWith(before, 'Inserted sentence'))
  expect((after.match(/w16du:dateUtc=/g) ?? []).length).toBe(2)

  // the edit lands inside the tracked paragraph: it is regenerated, and the
  // revision attributes (author/date/dateUtc) must survive
  const out2 = await applyOps(
    dir,
    input,
    [
      { op: 'findReplace', find: 'Inserted sentence', replace: 'INSERTED sentence' },
      // a text edit alone keeps the source bytes; the formatting forces the rebuild
      { op: 'setFont', target: { blockIndexes: [2] }, bold: true },
    ],
    'fr-inside',
  )
  const after2 = await documentXml(out2)
  expect(after2).toContain('INSERTED sentence')
  expect(paragraphWith(after2, 'INSERTED sentence')).toContain('<w:b/>')
  const ins = /<w:ins\b[^>]*>/.exec(after2)?.[0] ?? ''
  expect(ins).toContain('w:id="501"')
  expect(ins).toContain('w:author="Author A"')
  expect(ins).toContain('w:date="2026-01-01T10:00:00Z"')
  expect(ins).toContain('w16du:dateUtc="2026-01-01T10:00:00Z"')
})

// genoffice#3311: a text edit rebuilt the whole paragraph around the match
const REF =
  '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>'
const NBSP_OP = { op: 'findReplace', find: '\u00a0', replace: ' ', matchCase: true }
const REV = 'w:author="Author" w:date="2026-01-01T00:00:00Z"'

const MATCHED: Array<[string, string]> = [
  [
    'a styled comment reference',
    '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t xml:space="preserve">Alpha\u00a0beta</w:t></w:r>' +
      `<w:commentRangeEnd w:id="0"/>${REF}</w:p>`,
  ],
  [
    'comment anchors beside tracked changes',
    '<w:p><w:r><w:t xml:space="preserve">Alpha\u00a0beta </w:t></w:r><w:commentRangeStart w:id="0"/>' +
      `<w:del w:id="5" ${REV}><w:r><w:delText>old</w:delText></w:r></w:del>` +
      `<w:ins w:id="6" ${REV}><w:r><w:t>new</w:t></w:r></w:ins><w:commentRangeEnd w:id="0"/>${REF}</w:p>`,
  ],
  [
    'an id-less w:pPrChange',
    '<w:p><w:pPr><w:jc w:val="both"/><w:pPrChange w:author="Author"><w:pPr/></w:pPrChange></w:pPr>' +
      '<w:r><w:t xml:space="preserve">Alpha\u00a0beta</w:t></w:r></w:p>',
  ],
  [
    'runs with an empty w:rPr',
    '<w:p><w:r><w:rPr/><w:t xml:space="preserve">Alpha\u00a0beta</w:t></w:r>' +
      '<w:r><w:rPr/><w:t>, gamma</w:t></w:r></w:p>',
  ],
  [
    'paragraph and run attributes, proofing marks and several matches',
    '<w:p w:rsidR="00AB12CD"><w:proofErr w:type="spellStart"/><w:r w:rsidRPr="00AB12CE">' +
      '<w:t>Alpha\u00a0beta</w:t></w:r><w:proofErr w:type="spellEnd"/><w:r><w:tab/>' +
      '<w:t xml:space="preserve"> &amp; gamma\u00a0delta</w:t></w:r></w:p>',
  ],
]

it.each(MATCHED)('findReplace changes only the matched text beside %s', async (_, paragraph) => {
  const dir = tempDir()
  const input = join(dir, 'in.docx')
  writeFileSync(input, await buildDocx({ bodyXml: paragraph }))
  const after = await documentXml(await applyOps(dir, input, [NBSP_OP], 'nbsp'))
  expect(after).toBe((await documentXml(input)).replaceAll('\u00a0', ' '))
})

it.each([
  ['a😀', '😁b', '😀', 'a', '😁b'],
  ['\u4e00\u{20bb7}', '\u{20b9f}\u4e8c', '\u{20bb7}', '\u4e00', '\u{20b9f}\u4e8c'],
])('deleting a character keeps its neighbour in the next run whole: %s%s', async (...texts) => {
  const [one, two, find, oneNow, twoNow] = texts
  const runs = (x: string, y: string) =>
    `<w:p><w:r><w:t xml:space="preserve">${x}</w:t></w:r>` +
    `<w:r><w:t xml:space="preserve">${y}</w:t></w:r></w:p>`
  const dir = tempDir()
  const input = join(dir, 'in.docx')
  writeFileSync(input, await buildDocx({ bodyXml: runs(one, two) }))
  const op = { op: 'findReplace', find, replace: '', matchCase: true }
  const after = await documentXml(await applyOps(dir, input, [op], 'delete'))
  expect(after).toBe((await documentXml(input)).replace(runs(one, two), runs(oneNow, twoNow)))
})

it('keeps the comment reference style and a w:pPrChange in a regenerated paragraph', async () => {
  const dir = tempDir()
  const input = join(dir, 'in.docx')
  const change = '<w:pPrChange w:author="Author"><w:pPr/></w:pPrChange>'
  const body =
    `<w:p><w:pPr><w:jc w:val="both"/>${change}</w:pPr><w:commentRangeStart w:id="0"/>` +
    `<w:r><w:t>Alpha beta</w:t></w:r><w:commentRangeEnd w:id="0"/>${REF}</w:p>`
  writeFileSync(input, await buildDocx({ bodyXml: body }))
  const bold = { op: 'setFont', target: { blockIndexes: [0] }, bold: true }
  const after = await documentXml(await applyOps(dir, input, [bold], 'bold'))
  expect(after).toContain('<w:b/>')
  expect(after).toContain(REF)
  expect(after).toMatch(/<w:pPrChange [^>]*w:author="Author">/)
})
