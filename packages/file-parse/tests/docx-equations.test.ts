import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  buildBlankDocx,
  latexToOmml,
  mathParagraphXml,
  parseDocx,
  saveDocx,
} from '@genoffice/docx-engine'
import { docxToText } from '../src/docx'

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'

const RPR = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>'
const mRun = (text: string) => `<m:r>${RPR}<m:t>${text}</m:t></m:r>`

const HALF = `<m:oMath><m:f><m:num>${mRun('1')}</m:num><m:den>${mRun('2')}</m:den></m:f></m:oMath>`

const PYTHAGOREAN =
  '<m:oMath>' +
  `<m:sSup><m:e>${mRun('\u{1d44e}')}</m:e><m:sup>${mRun('2')}</m:sup></m:sSup>` +
  mRun('+') +
  `<m:sSup><m:e>${mRun('\u{1d44f}')}</m:e><m:sup>${mRun('2')}</m:sup></m:sSup>` +
  mRun('=') +
  `<m:sSup><m:e>${mRun('\u{1d450}')}</m:e><m:sup>${mRun('2')}</m:sup></m:sSup>` +
  '</m:oMath>'

const QUADRATIC =
  '<m:oMathPara><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr><m:oMath>' +
  mRun('\u{1d465}') +
  mRun('=') +
  `<m:f><m:fPr><m:ctrlPr>${RPR}</m:ctrlPr></m:fPr>` +
  `<m:num>${mRun('\u2212')}${mRun('\u{1d44f}')}${mRun('\u00b1')}` +
  `<m:rad><m:radPr><m:degHide m:val="on"/></m:radPr><m:deg/><m:e>` +
  `<m:sSup><m:e>${mRun('\u{1d44f}')}</m:e><m:sup>${mRun('2')}</m:sup></m:sSup>` +
  `${mRun('\u22124')}${mRun('\u{1d44e}\u{1d450}')}</m:e></m:rad></m:num>` +
  `<m:den>${mRun('2')}${mRun('\u{1d44e}')}</m:den></m:f>` +
  '</m:oMath></m:oMathPara>'

const AREA =
  '<m:oMath>' +
  mRun('\u{1d434}') +
  mRun('=') +
  mRun('\u{1d70b}') +
  `<m:sSup><m:e>${mRun('\u{1d45f}')}</m:e><m:sup>${mRun('2')}</m:sup></m:sSup>` +
  '</m:oMath>'

async function docx(body: string, extra: Record<string, string> = {}): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file(
    '_rels/.rels',
    '<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/word/document.xml"/></Relationships>',
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body>${body}</w:body></w:document>`,
  )
  zip.file(
    'word/styles.xml',
    `<w:styles ${NS}><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>`,
  )
  for (const [path, xml] of Object.entries(extra)) zip.file(path, xml)
  return zip.generateAsync({ type: 'uint8array' })
}

describe('docxToText OMML equations', () => {
  it('reads inline and display Word equations with structure and plain variables', async () => {
    const body =
      `<w:p><w:r><w:t xml:space="preserve">before </w:t></w:r>${PYTHAGOREAN}<w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>` +
      `<w:p>${QUADRATIC}</w:p>`
    expect(await docxToText(await docx(body))).toBe(
      'before a^2+b^2=c^2 after\nx=(\u2212b\u00b1\u221a(b^2\u22124ac))/2a',
    )
  })

  it('reads equations in a docx written by docx-engine', async () => {
    const blank = await parseDocx(await buildBlankDocx())
    const bytes = await saveDocx(blank, [
      {
        kind: 'generated',
        block: {
          type: 'paragraph',
          runs: [
            { text: 'Take ' },
            {
              text: '1/2',
              math: { omml: `<m:oMath>${latexToOmml('\\frac{1}{2}')}</m:oMath>` },
            },
            { text: ' of the dose.' },
          ],
        },
      },
      {
        kind: 'xml',
        xml: mathParagraphXml(latexToOmml('E = mc^2')),
      },
    ])
    expect(await docxToText(bytes)).toBe('Take 1/2 of the dose.\nE = mc^2')
  })

  it('reads equations inside headings, table cells, text boxes, footnotes and endnotes', async () => {
    const cell = (inner: string) => `<w:tc>${inner}</w:tc>`
    const box = (eq: string) => `<w:txbxContent><w:p>${eq}</w:p></w:txbxContent>`
    const body =
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t xml:space="preserve">Proof of </w:t></w:r>${PYTHAGOREAN}</w:p>` +
      `<w:tbl><w:tr>${cell('<w:p><w:r><w:t>Area</w:t></w:r></w:p>')}${cell(`<w:p>${AREA}</w:p>`)}</w:tr></w:tbl>` +
      `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>${box(HALF)}</w:drawing></mc:Choice>` +
      `<mc:Fallback><w:pict>${box(AREA)}</w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`
    const footnotes = `<w:footnotes ${NS}><w:footnote w:id="1"><w:p><w:r><w:t xml:space="preserve">See </w:t></w:r>${AREA}</w:p></w:footnote></w:footnotes>`
    const endnotes = `<w:endnotes ${NS}><w:endnote w:id="1"><w:p><w:r><w:t xml:space="preserve">Ratio </w:t></w:r>${HALF}</w:p></w:endnote></w:endnotes>`
    expect(
      await docxToText(
        await docx(body, {
          'word/footnotes.xml': footnotes,
          'word/endnotes.xml': endnotes,
        }),
      ),
    ).toBe(
      '# Proof of a^2+b^2=c^2\nArea | A=\u03c0r^2\n1/2\n\n## Footnotes\nSee A=\u03c0r^2\n## Endnotes\nRatio 1/2',
    )
  })

  it('preserves manual line breaks between stacked oMath fragments, and flattens them inside table cells', async () => {
    const brRun = '<m:r><m:rPr><m:sty m:val="p"/></m:rPr><w:br/></m:r>'
    const multi = `<m:oMathPara><m:oMath>${mRun('a=1')}${brRun}</m:oMath><m:oMath>${mRun('b=2')}</m:oMath></m:oMathPara>`
    const body =
      `<w:p>${multi}</w:p>` +
      `<w:tbl><w:tr><w:tc><w:p>${multi}</w:p></w:tc><w:tc><w:p><w:r><w:t>ok</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
    expect(await docxToText(await docx(body))).toBe('a=1\nb=2\na=1 b=2 | ok')
  })

  it('skips deleted equations and tracked deletions inside an equation while keeping insertions', async () => {
    const edited =
      `<m:oMath>${mRun('x=')}` +
      `<w:del w:id="1" w:author="Editor">${mRun('1')}</w:del>` +
      `<w:ins w:id="2" w:author="Editor">${mRun('2')}</w:ins></m:oMath>`
    const body =
      `<w:p><w:r><w:t xml:space="preserve">Keep </w:t></w:r>${edited}` +
      `<w:del w:id="3" w:author="Editor">${HALF}</w:del>` +
      `<w:moveFrom w:id="4" w:author="Editor">${AREA}</w:moveFrom></w:p>`
    expect(await docxToText(await docx(body))).toBe('Keep x=2')
  })

  it('decodes numeric character references, entities, bare ">" attributes and embedded w:t runs', async () => {
    const eq =
      '<m:oMath>' +
      `<m:nary><m:naryPr><m:chr m:val="&#x2211;"/></m:naryPr><m:sub>${mRun('i=1')}</m:sub><m:sup>${mRun('n')}</m:sup>` +
      `<m:e><m:d><m:dPr><m:begChr m:val="&lt;"/><m:endChr m:val=">"/></m:dPr><m:e>${mRun('&#x1D465;&#x2212;1')}</m:e></m:d></m:e></m:nary>` +
      `${mRun('&#xD800;&#0;&#x110000;')}<w:r><w:t xml:space="preserve"> mod </w:t></w:r>${mRun('p')}</m:oMath>`
    expect(await docxToText(await docx(`<w:p>${eq}</w:p>`))).toBe('\u2211_(i=1)^n <x\u22121> mod p')
  })

  it('handles self-closing, whitespace-closed, unclosed and hostile equation tags in linear time', async () => {
    const spaced = HALF.replace('</m:oMath>', '</m:oMath >')
    const body =
      `<w:p><w:r><w:t>A</w:t></w:r><m:oMath/><m:oMath></m:oMath><w:r><w:t>B</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t xml:space="preserve">L </w:t></w:r>${spaced}<w:r><w:t xml:space="preserve"> M </w:t></w:r>${HALF}</w:p>` +
      `<w:p><w:r><w:t xml:space="preserve">U1 </w:t></w:r><m:oMath><m:r><m:t>x=1</m:oMath></w:p>` +
      `<w:p><w:r><w:t xml:space="preserve">U2 </w:t></w:r><m:oMath><m:r><m:t>y=2</w:p>` +
      `<w:p><w:r><w:t xml:space="preserve">U3 </w:t></w:r><m:oMath>${mRun('z=')}<w:del><m:r><m:t>0</m:oMath></w:p>` +
      '<w:p><w:r><w:t>after</w:t></w:r></w:p>'
    expect(await docxToText(await docx(body))).toBe('AB\nL 1/2 M 1/2\nU1 x=1\nU2 y=2\nU3 z=\nafter')

    const start = performance.now()
    await docxToText(await docx(`<w:p>${'<m:oMath>'.repeat(80_000)}</w:p>`))
    await docxToText(await docx(`<w:p><m:oMath>${'<a '.repeat(80_000)}</m:oMath></w:p>`))
    await docxToText(await docx(`<w:p><m:oMath>${'<a "'.repeat(80_000)}</m:oMath></w:p>`))
    expect(performance.now() - start).toBeLessThan(5_000)
  })
})
