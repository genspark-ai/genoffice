import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { convertOdtToDocx } from '../src/index'

const NS =
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"' +
  ' xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"' +
  ' xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"' +
  ' xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"' +
  ' xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"' +
  ' xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"' +
  ' xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"'

async function convert(
  body: string,
  options: { automatic?: string; named?: string; master?: string } = {},
): Promise<JSZip> {
  const zip = new JSZip()
  zip.file(
    'content.xml',
    `<office:document-content ${NS}><office:automatic-styles>${options.automatic ?? ''}</office:automatic-styles>` +
      `<office:body><office:text>${body}</office:text></office:body></office:document-content>`,
  )
  zip.file(
    'styles.xml',
    `<office:document-styles ${NS}><office:styles>${options.named ?? ''}</office:styles>` +
      `<office:master-styles><style:master-page style:name="Standard">${options.master ?? ''}</style:master-page></office:master-styles>` +
      '</office:document-styles>',
  )
  const result = await convertOdtToDocx(await zip.generateAsync({ type: 'uint8array' }))
  return JSZip.loadAsync(result.docx)
}

const part = async (docx: JSZip, path: string): Promise<string> =>
  (await docx.file(path)?.async('string')) ?? ''

it("takes ODF's own defaults where no style states them, not Word's blank template", async () => {
  // a default paragraph style naming its face and size, and nothing about spacing or widows
  const docx = await convert('<text:p>Body</text:p>', {
    named:
      '<style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Serif" fo:font-size="12pt"/></style:default-style>',
  })
  const styles = await part(docx, 'word/styles.xml')
  const defaults = styles.slice(
    styles.indexOf('<w:docDefaults>'),
    styles.indexOf('</w:docDefaults>'),
  )
  // single spacing with no gap after a paragraph (1.15 lines and 6pt are Word's, not ODF's)
  expect(defaults).toContain('<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>')
  // no widow or orphan control unless the document asks for it
  expect(defaults).toContain('<w:widowControl w:val="0"/>')
  expect(defaults).toContain('w:ascii="Liberation Serif"')
  expect(defaults).toContain('<w:sz w:val="24"/>')
})

it('keeps widow control on when the default paragraph style asks for it', async () => {
  const docx = await convert('<text:p>Body</text:p>', {
    named:
      '<style:default-style style:family="paragraph"><style:paragraph-properties fo:widows="2" fo:orphans="2"/></style:default-style>',
  })
  expect(await part(docx, 'word/styles.xml')).toContain('<w:widowControl w:val="1"/>')
})

it("carries the first page style's header and footer, with the page number as a field", async () => {
  const docx = await convert('<text:p>Body</text:p>', {
    master:
      '<style:header><text:p>Running head</text:p></style:header>' +
      '<style:footer><text:p>Page <text:page-number text:select-page="current">1</text:page-number></text:p></style:footer>',
  })
  const files = Object.keys(docx.files)
  const header = files.find((name) => /^word\/header\d*\.xml$/.test(name))
  const footer = files.find((name) => /^word\/footer\d*\.xml$/.test(name))
  expect(header && (await part(docx, header))).toContain('Running head')
  const footerXml = footer ? await part(docx, footer) : ''
  expect(footerXml).toContain('Page ')
  expect(footerXml).toMatch(/PAGE/)
})

it('leaves out a header the page style hides or leaves empty', async () => {
  const docx = await convert('<text:p>Body</text:p>', {
    master:
      '<style:header style:display="false"><text:p>Hidden</text:p></style:header>' +
      '<style:footer><text:p> </text:p></style:footer>',
  })
  const files = Object.keys(docx.files)
  expect(files.some((name) => /^word\/(header|footer)\d*\.xml$/.test(name))).toBe(false)
})

const numbered =
  '<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1"/></text:list-style>'

it('counts on through a list that continues the last one of its style', async () => {
  const document = await part(
    await convert(
      '<text:list text:style-name="L"><text:list-item><text:p>One</text:p></text:list-item></text:list>' +
        '<text:p>Between</text:p>' +
        '<text:list text:style-name="L" text:continue-numbering="true"><text:list-item><text:p>Two</text:p></text:list-item></text:list>',
      { automatic: numbered },
    ),
    'word/document.xml',
  )
  const ids = [...document.matchAll(/<w:numId w:val="(\d+)"\/>/g)].map((match) => match[1])
  expect(ids).toHaveLength(2)
  // one numbering instance: the second list goes on at 2 instead of starting again at 1
  expect(ids[0]).toBe(ids[1])
})

it('counts on through a list that names the one it continues', async () => {
  const document = await part(
    await convert(
      '<text:list xml:id="first" text:style-name="L"><text:list-item><text:p>One</text:p></text:list-item></text:list>' +
        '<text:p>Between</text:p>' +
        '<text:list text:style-name="L" text:continue-list="first"><text:list-item><text:p>Two</text:p></text:list-item></text:list>',
      { automatic: numbered },
    ),
    'word/document.xml',
  )
  const ids = [...document.matchAll(/<w:numId w:val="(\d+)"\/>/g)].map((match) => match[1])
  expect(ids).toHaveLength(2)
  expect(ids[0]).toBe(ids[1])
})

it('starts a list afresh when it does not ask to continue', async () => {
  const document = await part(
    await convert(
      '<text:list text:style-name="L"><text:list-item><text:p>One</text:p></text:list-item></text:list>' +
        '<text:list text:style-name="L"><text:list-item><text:p>One again</text:p></text:list-item></text:list>',
      { automatic: numbered },
    ),
    'word/document.xml',
  )
  const ids = [...document.matchAll(/<w:numId w:val="(\d+)"\/>/g)].map((match) => match[1])
  expect(ids).toHaveLength(2)
  expect(ids[0]).not.toBe(ids[1])
})

it('keeps the spacing between list items, which ODF does not contract', async () => {
  const document = await part(
    await convert(
      '<text:list text:style-name="L"><text:list-item><text:p text:style-name="P">One</text:p></text:list-item>' +
        '<text:list-item><text:p text:style-name="P">Two</text:p></text:list-item></text:list>',
      {
        automatic:
          numbered +
          '<style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:margin-top="0.2cm" fo:margin-bottom="0.2cm"/></style:style>',
      },
    ),
    'word/document.xml',
  )
  // the List Paragraph style's contextual spacing would drop the gap between the items
  expect(document).toContain('<w:contextualSpacing w:val="0"/>')
})

it("draws a table cell's own borders and padding", async () => {
  const document = await part(
    await convert(
      '<table:table table:name="T"><table:table-column/><table:table-row>' +
        '<table:table-cell table:style-name="C"><text:p>Cell</text:p></table:table-cell>' +
        '</table:table-row></table:table>',
      {
        automatic:
          '<style:style style:name="C" style:family="table-cell"><style:table-cell-properties' +
          ' fo:border-top="0.5pt solid #000000" fo:border-bottom="1.5pt solid #ff0000"' +
          ' fo:border-left="none" fo:border-right="none" fo:padding="0.1cm"/></style:style>',
      },
    ),
    'word/document.xml',
  )
  const tcPr = document.slice(document.indexOf('<w:tcPr>'), document.indexOf('</w:tcPr>'))
  expect(tcPr).toContain('<w:tcBorders>')
  expect(tcPr).toMatch(/<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"\/>/)
  expect(tcPr).toMatch(/<w:bottom w:val="single" w:sz="12" w:space="0" w:color="FF0000"\/>/i)
  expect(tcPr).toContain('<w:left w:val="nil"/>')
  // 0.1cm is 57 twips on every edge
  expect(tcPr).toMatch(/<w:tcMar>.*<w:top w:w="57" w:type="dxa"\/>/)
})
