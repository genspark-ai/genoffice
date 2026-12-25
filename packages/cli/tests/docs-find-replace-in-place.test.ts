import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { buildDocx, type BuildDocxOptions } from '../../docx-engine/tests/helpers/build-docx'
import { run, tempDir } from './helpers'

/**
 * genoffice#3311: a findReplace in the body changes the matched text and nothing else. The
 * paragraph that holds the match keeps its run properties, run boundaries, comment and
 * bookmark anchors and revision records as bytes, and no other part of the package is rewritten.
 */

const NB = '\u00a0'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NEIGHBOUR = '<w:p w:rsidR="00CC"><w:r><w:rPr/><w:t>Neighbour</w:t></w:r></w:p>'
const REFERENCE =
  '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>'
const REVISION = 'w:author="Author" w:date="2026-01-01T00:00:00Z"'
const BOLD = '<w:rPr><w:b/></w:rPr>'
const UNBREAK = [{ op: 'findReplace', find: NB, replace: ' ', matchCase: true }]

async function entries(path: string): Promise<Record<string, string>> {
  const zip = await JSZip.loadAsync(readFileSync(path))
  const out: Record<string, string> = {}
  for (const [name, entry] of Object.entries(zip.files))
    if (!entry.dir) out[name] = await entry.async('string')
  return out
}

const bodyOf = (documentXml: string) =>
  documentXml.slice(documentXml.indexOf('<w:body>') + 8, documentXml.indexOf('<w:sectPr>'))

async function apply(
  bodyXml: string,
  ops: unknown[],
  options: Partial<BuildDocxOptions> = {},
  flags: string[] = [],
) {
  const dir = tempDir()
  const input = join(dir, 'in.docx')
  const out = join(dir, 'out.docx')
  writeFileSync(input, await buildDocx({ bodyXml, ...options }))
  writeFileSync(join(dir, 'ops.json'), JSON.stringify(ops))
  const result = await run([
    'docs',
    'apply',
    input,
    '--ops',
    join(dir, 'ops.json'),
    '--out',
    out,
    '--json',
    ...flags,
  ])
  expect(result.code, result.stderr).toBe(0)
  const before = await entries(input)
  const after = await entries(out)
  return { dir, out, before, after, body: bodyOf(after['word/document.xml']!) }
}

/** the whole package is the input's, except the text the edit names in word/document.xml */
function expectOnlyText(
  r: { before: Record<string, string>; after: Record<string, string> },
  edit: (documentXml: string) => string,
) {
  expect(r.after['word/document.xml']).toBe(edit(r.before['word/document.xml']!))
  expect(Object.keys(r.after).sort()).toEqual(Object.keys(r.before).sort())
  for (const name of Object.keys(r.before))
    if (name !== 'word/document.xml') expect(r.after[name], name).toBe(r.before[name])
}

const unbreak = (xml: string) => xml.replaceAll(NB, ' ')

describe('the four reported paragraphs come back byte for byte', () => {
  const cases: Record<string, string> = {
    'the comment reference run keeps its w:rStyle':
      `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t xml:space="preserve">Alpha${NB}beta</w:t></w:r>` +
      `<w:commentRangeEnd w:id="0"/>${REFERENCE}</w:p>`,
    'comment anchors stay outside w:del and w:ins':
      `<w:p><w:r><w:t xml:space="preserve">Alpha${NB}beta </w:t></w:r><w:commentRangeStart w:id="0"/>` +
      `<w:del w:id="5" ${REVISION}><w:r><w:delText>old</w:delText></w:r></w:del>` +
      `<w:ins w:id="6" ${REVISION}><w:r><w:t>new</w:t></w:r></w:ins>` +
      `<w:commentRangeEnd w:id="0"/>${REFERENCE}</w:p>`,
    'a w:pPrChange without w:id gains none':
      '<w:p><w:pPr><w:jc w:val="both"/><w:pPrChange w:author="Author"><w:pPr/></w:pPrChange></w:pPr>' +
      `<w:r><w:t xml:space="preserve">Alpha${NB}beta</w:t></w:r></w:p>`,
    'runs with an empty w:rPr are not merged':
      `<w:p><w:r><w:rPr/><w:t xml:space="preserve">Alpha${NB}beta</w:t></w:r>` +
      '<w:r><w:rPr/><w:t>, gamma</w:t></w:r></w:p>',
  }
  for (const [name, paragraph] of Object.entries(cases))
    it(name, async () => {
      const r = await apply(paragraph + NEIGHBOUR, UNBREAK)
      expect(r.body).toBe(unbreak(paragraph) + NEIGHBOUR)
      expectOnlyText(r, unbreak)
    })
})

describe('what sits around the match', () => {
  const MATCH = `<w:r w:rsidR="00AB12CD"><w:t xml:space="preserve">Alpha${NB}beta</w:t></w:r>`
  const bodies: Record<string, string> = {
    'a comment that starts here and ends in the next paragraph':
      `<w:p><w:commentRangeStart w:id="0"/>${MATCH}</w:p>` +
      `<w:p><w:r><w:t>Neighbour</w:t></w:r><w:commentRangeEnd w:id="0"/>${REFERENCE}</w:p>`,
    'bookmarks that cross paragraphs keep their ends and ids':
      '<w:p><w:bookmarkStart w:id="1" w:name="above"/><w:r><w:t>Neighbour</w:t></w:r></w:p>' +
      `<w:p>${MATCH}<w:bookmarkEnd w:id="1"/></w:p>` +
      `<w:p><w:bookmarkStart w:id="2" w:name="below"/>${MATCH}</w:p>` +
      '<w:p><w:r><w:t>Neighbour</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>',
    'move range markers keep their ids':
      `<w:p><w:moveFromRangeStart w:id="7" ${REVISION} w:name="move1"/>` +
      `<w:moveFrom w:id="8" ${REVISION}><w:r><w:t>moved</w:t></w:r></w:moveFrom>` +
      `<w:moveFromRangeEnd w:id="7"/>${MATCH}</w:p>` +
      `<w:p><w:moveToRangeStart w:id="9" ${REVISION} w:name="move1"/>` +
      `<w:moveTo w:id="10" ${REVISION}><w:r><w:t>moved</w:t></w:r></w:moveTo>` +
      '<w:moveToRangeEnd w:id="9"/></w:p>',
    'a content control around two paragraphs':
      '<w:sdt><w:sdtPr><w:tag w:val="group"/></w:sdtPr><w:sdtContent>' +
      `<w:p>${MATCH}</w:p><w:p><w:r><w:t>Neighbour</w:t></w:r></w:p><w:p>${MATCH}</w:p>` +
      '</w:sdtContent></w:sdt>',
    'a content control inside the paragraph':
      '<w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r><w:sdt><w:sdtPr><w:id w:val="77"/>' +
      `<w:tag w:val="name"/></w:sdtPr><w:sdtContent>${MATCH}</w:sdtContent></w:sdt></w:p>`,
    'a list item, a heading without a style of its own and a section break':
      '<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/>' +
      `</w:numPr></w:pPr>${MATCH}</w:p>` +
      `<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr>${MATCH}</w:p>` +
      `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>${MATCH}</w:p>` +
      '<w:p><w:r><w:t>Neighbour</w:t></w:r></w:p>',
    'a footnote mark, a picture, a tab and a line break':
      `<w:p>${MATCH}<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>` +
      '<w:footnoteReference w:id="2"/></w:r><w:r><w:drawing><wp:inline>' +
      '<wp:extent cx="914400" cy="914400"/><a:graphic><a:graphicData ' +
      'uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill>' +
      '<a:blip r:embed="rId10"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline>' +
      `</w:drawing></w:r><w:r w:rsidR="00EE"><w:tab/><w:t>x${NB}y</w:t><w:br/><w:t>z</w:t></w:r></w:p>`,
    'a neighbour whose note mark the model numbers on its own':
      `<w:p>${MATCH}</w:p><w:p><w:r w:rsidR="00CC"><w:t>Neighbour</w:t></w:r>` +
      '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r></w:p>',
    'a table cell, beside a cell that holds no match':
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
      '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
      `<w:p><w:commentRangeStart w:id="0"/>${MATCH}<w:commentRangeEnd w:id="0"/>${REFERENCE}</w:p></w:tc>` +
      '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
      '<w:p w:rsidR="00DD"><w:r><w:rPr/><w:t>Neighbour</w:t></w:r><w:r><w:rPr/><w:t> cell</w:t></w:r></w:p>' +
      '</w:tc></w:tr></w:tbl><w:p><w:r><w:t>after</w:t></w:r></w:p>',
  }
  for (const [name, body] of Object.entries(bodies))
    it(name, async () => {
      const r = await apply(body, UNBREAK, { withNumbering: true, withImage: true })
      expectOnlyText(r, unbreak)
    })

  it('comments, people and styles parts are not rewritten', async () => {
    const part = (path: string, type: string, xml: string) => ({
      path: `word/${path}`,
      xml: DECL + xml,
      contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml`,
    })
    const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'
    const r = await apply(
      `<w:p><w:commentRangeStart w:id="0"/>${MATCH}<w:commentRangeEnd w:id="0"/>${REFERENCE}</w:p>` +
        `<w:p><w:r><w:t>Neighbour</w:t></w:r><w:ins w:id="40" ${REVISION}><w:r><w:t>added</w:t></w:r></w:ins></w:p>`,
      UNBREAK,
      {
        stylesXml:
          `${DECL}<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US"/></w:rPr>` +
          '</w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal">' +
          '<w:name w:val="Normal"/><w:rsid w:val="00AB12CD"/></w:style>' +
          '<w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/>' +
          '<w:rPr><w:sz w:val="16"/></w:rPr></w:style></w:styles>',
        extraParts: [
          part(
            'comments.xml',
            'comments',
            `<w:comments ${W}><w:comment w:id="0" w:author="Jane Roe" w:date="2026-01-01T00:00:00Z" ` +
              `w:initials="JR"><w:p><w:r><w:annotationRef/></w:r><w:r><w:t>Check${NB}this</w:t></w:r></w:p>` +
              '</w:comment></w:comments>',
          ),
          part(
            'people.xml',
            'people',
            `<w15:people ${W15}><w15:person w15:author="Jane Roe"><w15:presenceInfo ` +
              'w15:providerId="None" w15:userId="Jane Roe"/></w15:person></w15:people>',
          ),
          part(
            'settings.xml',
            'settings',
            `<w:settings ${W}><w:zoom w:percent="100"/></w:settings>`,
          ),
        ],
        extraRels:
          `<Relationship Id="rId20" Type="${REL}/comments" Target="comments.xml"/>` +
          '<Relationship Id="rId21" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/>' +
          `<Relationship Id="rId23" Type="${REL}/settings" Target="settings.xml"/>`,
      },
    )
    expectOnlyText(r, unbreak)
  })
})

describe('the replacement itself', () => {
  const NEXT = '<w:r w:rsidR="00BB"><w:t>next</w:t></w:r>'
  const cases: Array<{
    name: string
    paragraph: string
    op: { find: string; replace: string; matchCase?: boolean }
    expected: string
  }> = [
    {
      name: 'matchCase false, every occurrence',
      paragraph: '<w:p><w:r w:rsidR="00AA"><w:t>Hello WORLD and world</w:t></w:r></w:p>',
      op: { find: 'world', replace: 'planet', matchCase: false },
      expected: '<w:p><w:r w:rsidR="00AA"><w:t>Hello planet and planet</w:t></w:r></w:p>',
    },
    {
      name: 'a longer replacement in two runs',
      paragraph:
        '<w:p><w:r w:rsidR="00AA"><w:t>a-b</w:t></w:r><w:r w:rsidR="00BB"><w:t>-c</w:t></w:r></w:p>',
      op: { find: '-', replace: ' to ' },
      expected:
        '<w:p><w:r w:rsidR="00AA"><w:t>a to b</w:t></w:r>' +
        '<w:r w:rsidR="00BB"><w:t xml:space="preserve"> to c</w:t></w:r></w:p>',
    },
    {
      name: 'an empty replacement that takes all of a run leaves the run',
      paragraph:
        `<w:p><w:r w:rsidR="00AA"><w:t>keep</w:t></w:r><w:r>${BOLD}<w:t>drop</w:t></w:r>` +
        '<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>',
      op: { find: 'drop', replace: '' },
      expected:
        `<w:p><w:r w:rsidR="00AA"><w:t>keep</w:t></w:r><w:r>${BOLD}<w:t></w:t></w:r>` +
        '<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>',
    },
    {
      name: 'a match across two runs lands in the run it starts in',
      paragraph:
        '<w:p><w:r w:rsidR="00AA"><w:t>Hel</w:t></w:r><w:r w:rsidR="00BB"><w:t>lo there</w:t></w:r></w:p>',
      op: { find: 'Hello', replace: 'Bye' },
      expected:
        '<w:p><w:r w:rsidR="00AA"><w:t>Bye</w:t></w:r>' +
        '<w:r w:rsidR="00BB"><w:t xml:space="preserve"> there</w:t></w:r></w:p>',
    },
    {
      name: 'a match across a bold and a plain run takes the formatting it starts in',
      paragraph: `<w:p><w:r>${BOLD}<w:t>Hel</w:t></w:r><w:r><w:t>lo there</w:t></w:r></w:p>`,
      op: { find: 'Hello', replace: 'Bye' },
      expected: `<w:p><w:r>${BOLD}<w:t>Bye</w:t></w:r><w:r><w:t xml:space="preserve"> there</w:t></w:r></w:p>`,
    },
    {
      name: 'a match inside a tracked insertion stays in it',
      paragraph:
        `<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r><w:ins w:id="1" ${REVISION}>` +
        '<w:r><w:t>new word</w:t></w:r></w:ins></w:p>',
      op: { find: 'word', replace: 'term' },
      expected:
        `<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r><w:ins w:id="1" ${REVISION}>` +
        '<w:r><w:t>new term</w:t></w:r></w:ins></w:p>',
    },
    {
      name: 'deleted text and a match across an insertion boundary are left alone',
      paragraph:
        `<w:p><w:r><w:t>wo</w:t></w:r><w:ins w:id="1" ${REVISION}><w:r><w:t>rd</w:t></w:r></w:ins>` +
        `<w:del w:id="2" ${REVISION}><w:r><w:delText>word</w:delText></w:r></w:del>` +
        '<w:r><w:t xml:space="preserve"> and word</w:t></w:r></w:p>',
      op: { find: 'word', replace: 'term' },
      expected:
        `<w:p><w:r><w:t>wo</w:t></w:r><w:ins w:id="1" ${REVISION}><w:r><w:t>rd</w:t></w:r></w:ins>` +
        `<w:del w:id="2" ${REVISION}><w:r><w:delText>word</w:delText></w:r></w:del>` +
        '<w:r><w:t xml:space="preserve"> and term</w:t></w:r></w:p>',
    },
    {
      name: 'hyperlink text',
      paragraph:
        '<w:p><w:r><w:t xml:space="preserve">see </w:t></w:r><w:hyperlink r:id="rId40" w:history="1">' +
        '<w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>the word</w:t></w:r></w:hyperlink></w:p>',
      op: { find: 'word', replace: 'term' },
      expected:
        '<w:p><w:r><w:t xml:space="preserve">see </w:t></w:r><w:hyperlink r:id="rId40" w:history="1">' +
        '<w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>the term</w:t></w:r></w:hyperlink></w:p>',
    },
    {
      name: 'the result of a field, complex or simple',
      paragraph:
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
        '<w:r><w:instrText xml:space="preserve"> REF word \\h </w:instrText></w:r>' +
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>word</w:t></w:r>' +
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
        '<w:fldSimple w:instr=" AUTHOR "><w:r><w:t>word</w:t></w:r></w:fldSimple></w:p>',
      op: { find: 'word', replace: 'term' },
      expected:
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
        '<w:r><w:instrText xml:space="preserve"> REF word \\h </w:instrText></w:r>' +
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>term</w:t></w:r>' +
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
        '<w:fldSimple w:instr=" AUTHOR "><w:r><w:t>term</w:t></w:r></w:fldSimple></w:p>',
    },
    {
      name: 'text that now ends with a space gets xml:space',
      paragraph: `<w:p><w:r w:rsidR="00AA"><w:t>word</w:t></w:r>${NEXT}</w:p>`,
      op: { find: 'word', replace: 'word ' },
      expected: `<w:p><w:r w:rsidR="00AA"><w:t xml:space="preserve">word </w:t></w:r>${NEXT}</w:p>`,
    },
    {
      name: 'markup characters in the replacement are escaped, entities beside it stay as written',
      paragraph: '<w:p><w:r w:rsidR="00AA"><w:t>a&#160;&amp; word &quot;x&quot;</w:t></w:r></w:p>',
      op: { find: 'word', replace: '<b> & "q"' },
      expected:
        '<w:p><w:r w:rsidR="00AA"><w:t>a&#160;&amp; &lt;b&gt; &amp; "q" &quot;x&quot;</w:t></w:r></w:p>',
    },
    {
      name: 'right-to-left text',
      paragraph:
        '<w:p><w:pPr><w:bidi/></w:pPr><w:r w:rsidR="00AA"><w:rPr><w:rtl/></w:rPr>' +
        '<w:t>\u05e9\u05dc\u05d5\u05dd word</w:t></w:r></w:p>',
      op: { find: 'word', replace: 'term' },
      expected:
        '<w:p><w:pPr><w:bidi/></w:pPr><w:r w:rsidR="00AA"><w:rPr><w:rtl/></w:rPr>' +
        '<w:t>\u05e9\u05dc\u05d5\u05dd term</w:t></w:r></w:p>',
    },
  ]
  for (const c of cases)
    it(c.name, async () => {
      const r = await apply(c.paragraph + NEIGHBOUR, [{ op: 'findReplace', ...c.op }], {
        extraRels: `<Relationship Id="rId40" Type="${REL}/hyperlink" Target="https://example.com/" TargetMode="External"/>`,
      })
      expect(r.body).toBe(c.expected + NEIGHBOUR)
      expectOnlyText(r, (xml) => xml.replace(c.paragraph, c.expected))
    })
})

describe('edits that are more than text are written as before', () => {
  const PARAGRAPH = '<w:p><w:r w:rsidR="00AA"><w:t>a word</w:t></w:r></w:p>'

  it('--track records the replacement as a deletion and an insertion', async () => {
    const r = await apply(
      PARAGRAPH + NEIGHBOUR,
      [{ op: 'findReplace', find: 'word', replace: 'term' }],
      {},
      ['--track'],
    )
    expect(r.body).toMatch(/<w:ins [^>]*><w:r><w:t[^>]*>term<\/w:t><\/w:r><\/w:ins>/)
    expect(r.body).toMatch(/<w:del [^>]*><w:r><w:delText[^>]*>word<\/w:delText><\/w:r><\/w:del>/)
    expect(r.body.endsWith(NEIGHBOUR)).toBe(true)
  })

  it('a tab in the replacement becomes w:tab', async () => {
    const r = await apply(PARAGRAPH + NEIGHBOUR, [{ op: 'findReplace', find: ' ', replace: '\t' }])
    expect(r.body).toContain('<w:tab/>')
    expect(r.body).not.toContain('\t')
    expect(r.body.endsWith(NEIGHBOUR)).toBe(true)
  })

  it('a formatting op on the same paragraph still applies', async () => {
    const r = await apply(PARAGRAPH + NEIGHBOUR, [
      { op: 'findReplace', find: 'word', replace: 'term' },
      { op: 'setFont', target: { blockIndexes: [0] }, bold: true },
    ])
    expect(r.body).toContain('term')
    expect(r.body).toMatch(/<w:b\/>/)
    expect(r.body.endsWith(NEIGHBOUR)).toBe(true)
  })
})

it('a paragraph edited in place reads back as the same text and is left alone by the next save', async () => {
  const emptied = `<w:p><w:r w:rsidR="00AA"><w:t>keep</w:t></w:r><w:r>${BOLD}<w:t>drop</w:t></w:r></w:p>`
  const first = await apply(emptied + NEIGHBOUR, [{ op: 'findReplace', find: 'drop', replace: '' }])
  const read = (await run(['docs', 'read', first.out, '--json'])).json()
  expect(JSON.stringify(read.detail)).toContain('keep')
  expect(JSON.stringify(read.detail)).not.toContain('drop')

  const opsPath = join(first.dir, 'second.json')
  const second = join(first.dir, 'second.docx')
  writeFileSync(
    opsPath,
    JSON.stringify([{ op: 'findReplace', find: 'Neighbour', replace: 'Next' }]),
  )
  const result = await run([
    'docs',
    'apply',
    first.out,
    '--ops',
    opsPath,
    '--out',
    second,
    '--json',
  ])
  expect(result.code, result.stderr).toBe(0)
  expect(bodyOf((await entries(second))['word/document.xml']!)).toBe(
    first.body.replace('Neighbour', 'Next'),
  )
})
