import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { buildDocx } from '../../docx-engine/tests/helpers/build-docx'
import { run, tempDir } from './helpers'

/** genoffice#3021: findReplace reaches headers, footers and comments when its target names them. */

const ZW = '\u200b'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'

const HEADER =
  '<w:p><w:pPr><w:pStyle w:val="Header"/><w:jc w:val="right"/></w:pPr>' +
  `<w:r><w:rPr><w:b/><w:color w:val="1F3864"/></w:rPr><w:t>Short${ZW}Title</w:t></w:r></w:p>` +
  '<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:t>Second line</w:t></w:r></w:p>'
const FOOTER = `<w:p><w:r><w:t>Filed${ZW}copy</w:t></w:r></w:p>`
const COMMENTS =
  `${XML_DECL}<w:comments ${W_NS} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">` +
  '<w:comment w:id="0" w:author="T" w:initials="T"><w:p w14:paraId="0A000001">' +
  '<w:pPr><w:pStyle w:val="CommentText"/></w:pPr>' +
  `<w:r><w:rPr><w:i/></w:rPr><w:t>Note${ZW}here</w:t></w:r></w:p></w:comment>` +
  '<w:comment w:id="1" w:author="U"><w:p w14:paraId="0A000002">' +
  `<w:r><w:t xml:space="preserve">Reply ${ZW}</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>agreed</w:t></w:r></w:p></w:comment>` +
  '<w:comment w:id="2" w:author="U"><w:p w14:paraId="0A000003"><w:r><w:t>Clean</w:t></w:r></w:p></w:comment>' +
  '</w:comments>'
const COMMENTS_EXT =
  `${XML_DECL}<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">` +
  '<w15:commentEx w15:paraId="0A000001" w15:done="0"/>' +
  '<w15:commentEx w15:paraId="0A000002" w15:paraIdParent="0A000001" w15:done="0"/>' +
  '<w15:commentEx w15:paraId="0A000003" w15:done="0"/></w15:commentsEx>'
const BODY =
  `<w:p><w:r><w:t>Body${ZW}text</w:t></w:r></w:p>` +
  '<w:p><w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="2"/><w:r><w:t>Commented</w:t></w:r>' +
  '<w:commentRangeEnd w:id="0"/><w:commentRangeEnd w:id="2"/>' +
  '<w:r><w:commentReference w:id="0"/></w:r><w:r><w:commentReference w:id="1"/></w:r>' +
  '<w:r><w:commentReference w:id="2"/></w:r></w:p>'

const COMMENT_PARTS = {
  extraRels:
    `<Relationship Id="rIdC1" Type="${REL}/comments" Target="comments.xml"/>` +
    '<Relationship Id="rIdC2" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>',
  extraParts: [
    { path: 'word/comments.xml', xml: COMMENTS, contentType: `${WML}.comments+xml` },
    {
      path: 'word/commentsExtended.xml',
      xml: COMMENTS_EXT,
      contentType: 'application/vnd.ms-word.commentsExtended+xml',
    },
  ],
}

async function fixture(dir: string, options: Partial<Parameters<typeof buildDocx>[0]> = {}) {
  const path = join(dir, 'in.docx')
  writeFileSync(
    path,
    await buildDocx({
      bodyXml: BODY,
      headerXml: HEADER,
      footerXml: FOOTER,
      ...COMMENT_PARTS,
      ...options,
    }),
  )
  return path
}

async function parts(path: string): Promise<Record<string, string>> {
  const zip = await JSZip.loadAsync(readFileSync(path))
  const out: Record<string, string> = {}
  for (const [name, entry] of Object.entries(zip.files))
    if (!entry.dir) out[name] = await entry.async('string')
  return out
}

async function apply(
  dir: string,
  input: string,
  ops: unknown[],
  name: string,
  flags: string[] = [],
) {
  const opsPath = join(dir, `${name}.json`)
  const out = join(dir, `${name}.docx`)
  writeFileSync(opsPath, JSON.stringify(ops))
  const result = await run([
    'docs',
    'apply',
    input,
    '--ops',
    opsPath,
    '--out',
    out,
    '--json',
    ...flags,
  ])
  return { result, out }
}

const strip = (scope: unknown) => [
  {
    op: 'findReplace',
    find: ZW,
    replace: '',
    matchCase: true,
    ...(scope ? { target: { scope } } : {}),
  },
]

it('named parts only: header and comments lose the character, every other byte stays', async () => {
  const dir = tempDir()
  const input = await fixture(dir)
  const before = await parts(input)
  const { result, out } = await apply(dir, input, strip(['headers', 'comments']), 'parts')
  expect(result.code, result.stderr).toBe(0)
  expect(result.json().detail.results[0].output).toBe(
    'headers: 1 occurrence(s) (word/header1.xml: 1); comments: 2 occurrence(s) (comment 0: 1, comment 1: 1)',
  )
  const after = await parts(out)
  // pStyle, rPr and the untouched second paragraph are the input's bytes
  expect(after['word/header1.xml']).toBe(before['word/header1.xml']!.replace(ZW, ''))
  expect(after['word/comments.xml']).toBe(before['word/comments.xml']!.replaceAll(ZW, ''))
  for (const name of Object.keys(before)) {
    if (name === 'word/header1.xml' || name === 'word/comments.xml') continue
    expect(after[name], name).toBe(before[name])
  }
  expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort())

  const listed = (await run(['docs', 'read', out, '--comments', '--json'])).json().detail.comments
  expect(listed.map((c: { text: string }) => c.text)).toEqual(['Notehere', 'Reply agreed', 'Clean'])
})

it('a list with the body cleans all of them and reports each', async () => {
  const dir = tempDir()
  const input = await fixture(dir)
  const { result, out } = await apply(
    dir,
    input,
    strip(['body', 'headers', 'footers', 'comments']),
    'all',
  )
  expect(result.code, result.stderr).toBe(0)
  expect(result.json().detail.results[0].output).toBe(
    'body: Replaced 1 occurrence(s) across 1 block(s); headers: 1 occurrence(s) (word/header1.xml: 1); ' +
      'footers: 1 occurrence(s) (word/footer1.xml: 1); comments: 2 occurrence(s) (comment 0: 1, comment 1: 1)',
  )
  const after = await parts(out)
  for (const name of ['document', 'header1', 'footer1', 'comments'])
    expect(after[`word/${name}.xml`], name).not.toContain(ZW)
  expect(after['word/commentsExtended.xml']).toBe(COMMENTS_EXT)
})

it('a single scope and the default call stay within their part', async () => {
  const dir = tempDir()
  const input = await fixture(dir)
  const before = await parts(input)

  const footers = await apply(dir, input, strip('footers'), 'footers')
  expect(footers.result.code, footers.result.stderr).toBe(0)
  const footerOnly = await parts(footers.out)
  expect(footerOnly['word/footer1.xml']).toBe(before['word/footer1.xml']!.replace(ZW, ''))
  for (const name of ['document', 'header1', 'comments'])
    expect(footerOnly[`word/${name}.xml`], name).toBe(before[`word/${name}.xml`])

  const plain = await apply(dir, input, strip(undefined), 'default')
  expect(plain.result.code, plain.result.stderr).toBe(0)
  expect(plain.result.json().detail.results[0].output).toBe(
    'Replaced 1 occurrence(s) across 1 block(s)',
  )
  const viaList = await apply(dir, input, strip(['document']), 'document')
  expect(viaList.result.json().detail.results[0].output).toBe(
    'Replaced 1 occurrence(s) across 1 block(s)',
  )
  const body = await parts(plain.out)
  expect(body['word/document.xml']).not.toContain(ZW)
  expect(await parts(viaList.out)).toEqual(body)
  for (const name of ['header1', 'footer1', 'comments'])
    expect(body[`word/${name}.xml`], name).toBe(before[`word/${name}.xml`])
})

it('a match across runs keeps both runs, tracked deletions and field instructions are skipped', async () => {
  const dir = tempDir()
  const header =
    '<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>' +
    '<w:r><w:rPr><w:b/></w:rPr><w:t>Case 12</w:t></w:r>' +
    '<w:r><w:rPr><w:i/></w:rPr><w:t>34 open</w:t></w:r>' +
    '<w:del w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>1234</w:delText></w:r></w:del>' +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DOCPROPERTY 1234 </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
  const input = await fixture(dir, { headerXml: header })
  const before = await parts(input)
  const { result, out } = await apply(
    dir,
    input,
    [{ op: 'findReplace', find: '1234', replace: '77', target: { scope: 'headers' } }],
    'runs',
  )
  expect(result.code, result.stderr).toBe(0)
  expect(result.json().detail.results[0].output).toBe(
    'headers: 1 occurrence(s) (word/header1.xml: 1)',
  )
  expect((await parts(out))['word/header1.xml']).toBe(
    before['word/header1.xml']!.replace('<w:t>Case 12</w:t>', '<w:t>Case 77</w:t>').replace(
      '<w:t>34 open</w:t>',
      '<w:t xml:space="preserve"> open</w:t>',
    ),
  )
})

it('a header shared by two sections is edited and counted once; first-page parts are covered', async () => {
  const dir = tempDir()
  const input = await fixture(dir, {
    bodyXml:
      '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/>' +
      '<w:headerReference w:type="first" r:id="rIdH2"/><w:titlePg/></w:sectPr></w:pPr>' +
      '<w:r><w:t>Section one</w:t></w:r></w:p><w:p><w:r><w:t>Section two</w:t></w:r></w:p>',
    extraRels: `<Relationship Id="rIdH2" Type="${REL}/header" Target="header2.xml"/>`,
    extraParts: [
      {
        path: 'word/header2.xml',
        xml: `${XML_DECL}<w:hdr ${W_NS}><w:p><w:r><w:t>First${ZW}page${ZW}</w:t></w:r></w:p></w:hdr>`,
        contentType: `${WML}.header+xml`,
      },
    ],
  })
  const { result, out } = await apply(dir, input, strip('headers'), 'shared')
  expect(result.code, result.stderr).toBe(0)
  expect(result.json().detail.results[0].output).toBe(
    'headers: 3 occurrence(s) (word/header1.xml: 1, word/header2.xml: 2)',
  )
  const after = await parts(out)
  expect(after['word/header1.xml']).not.toContain(ZW)
  expect(after['word/header2.xml']).not.toContain(ZW)
  expect(after['word/footer1.xml']).toContain(ZW)
})

it('no match in the named parts is rejected like a body miss, and a second run finds nothing', async () => {
  const dir = tempDir()
  const input = await fixture(dir)
  const first = await apply(dir, input, strip(['headers', 'footers', 'comments']), 'first')
  expect(first.result.code, first.result.stderr).toBe(0)
  const second = await apply(dir, first.out, strip(['headers', 'footers', 'comments']), 'second')
  expect(second.result.code).toBe(1)
  expect(second.result.json().message).toContain('No matching blocks')
  expect(second.result.json().detail.failures[0].reason).toBe('target_not_found')
  expect(existsSync(second.out)).toBe(false)

  // the body still matches: the batch goes through and the clean parts keep their bytes
  const again = await apply(dir, first.out, strip(['document', 'headers', 'comments']), 'again')
  expect(again.result.code, again.result.stderr).toBe(0)
  expect(again.result.json().detail.results[0].output).toBe(
    'body: Replaced 1 occurrence(s) across 1 block(s); headers: 0 occurrence(s); comments: 0 occurrence(s)',
  )
  const cleaned = await parts(first.out)
  const after = await parts(again.out)
  for (const name of ['header1', 'footer1', 'comments'])
    expect(after[`word/${name}.xml`], name).toBe(cleaned[`word/${name}.xml`])
})

it('a document without headers, footers or comments gets no new part', async () => {
  const dir = tempDir()
  const input = join(dir, 'in.docx')
  writeFileSync(
    input,
    await buildDocx({ bodyXml: `<w:p><w:r><w:t>Body${ZW}text</w:t></w:r></w:p>` }),
  )
  const none = await apply(dir, input, strip(['headers', 'footers', 'comments']), 'none')
  expect(none.result.code).toBe(1)
  expect(none.result.json().message).toContain('No matching blocks')
  const all = await apply(dir, input, strip(['document', 'headers', 'footers', 'comments']), 'all')
  expect(all.result.code, all.result.stderr).toBe(0)
  expect(Object.keys(await parts(all.out)).sort()).toEqual(Object.keys(await parts(input)).sort())
})

it('refuses what it cannot do instead of skipping it', async () => {
  const dir = tempDir()
  const input = await fixture(dir)
  const tracked = await apply(dir, input, strip('headers'), 'tracked', ['--track'])
  expect(tracked.result.code).toBe(1)
  expect(tracked.result.json().message).toContain('not recorded as a tracked change')

  const mixed = await apply(
    dir,
    input,
    [{ op: 'findReplace', find: ZW, replace: '', target: { scope: 'headers', blockIndexes: [0] } }],
    'mixed',
  )
  expect(mixed.result.code).toBe(1)
  expect(mixed.result.json().message).toContain('takes scope only')

  const unknown = await apply(dir, input, strip(['headers', 'footnotes']), 'unknown')
  expect(unknown.result.code).toBe(1)
  expect(unknown.result.json().message).toContain('got "footnotes"')

  const empty = await apply(
    dir,
    input,
    [{ op: 'findReplace', find: '', replace: '', target: { scope: 'comments' } }],
    'empty',
  )
  expect(empty.result.code).toBe(1)
  expect(empty.result.json().message).toContain('find must not be empty')

  const after = await apply(
    dir,
    input,
    [...strip('headers'), { op: 'set_header_footer', kind: 'header', text: 'New' }],
    'after',
  )
  expect(after.result.code).toBe(1)
  expect(after.result.json().message).toContain('separate `genoffice docs apply` runs')
  const beforeOp = await apply(
    dir,
    input,
    [{ op: 'reply_comment', parentId: '0', text: 'ok' }, ...strip('comments')],
    'before',
  )
  expect(beforeOp.result.code).toBe(1)
  expect(beforeOp.result.json().message).toContain('separate `genoffice docs apply` runs')
})

it('a header whose relationship target is written ./header1.xml is reached', async () => {
  const dir = tempDir()
  const input = await fixture(dir)
  const zip = await JSZip.loadAsync(readFileSync(input))
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
  expect(rels).toContain('Target="header1.xml"')
  zip.file(
    'word/_rels/document.xml.rels',
    rels.replace('Target="header1.xml"', 'Target="./header1.xml"'),
  )
  writeFileSync(input, await zip.generateAsync({ type: 'uint8array' }))
  const { result, out } = await apply(dir, input, strip('headers'), 'dot-target')
  expect(result.code, result.stderr).toBe(0)
  expect((await parts(out))['word/header1.xml']).not.toContain(ZW)
})
