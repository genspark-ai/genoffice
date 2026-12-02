import { describe, expect, it } from 'vitest'
import { parseDocx, previewFontSettings } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const BODY = '<w:p><w:r><w:t>Generated body text</w:t></w:r></w:p>'

const THEME_PART = {
  path: 'word/theme/theme1.xml',
  xml:
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T">' +
    '<a:themeElements><a:fontScheme name="T">' +
    '<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>' +
    '</a:fontScheme></a:themeElements></a:theme>',
  contentType: 'application/vnd.openxmlformats-officedocument.theme+xml',
}

function stylesXml(rPrDefault: string) {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${NS}>` +
    `<w:docDefaults>${rPrDefault}<w:pPrDefault/></w:docDefaults>` +
    '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/>' +
    '<w:rPr><w:sz w:val="56"/></w:rPr></w:style></w:styles>'
  )
}

describe('docDefaults without any Latin font slot', () => {
  it('empty rPrDefault, no theme: Word falls back to Times New Roman', async () => {
    const doc = await parseDocx(
      await buildDocx({ bodyXml: BODY, stylesXml: stylesXml('<w:rPrDefault/>') }),
    )
    expect(doc.docDefaults?.asciiFont).toBe('Times New Roman')
    expect(doc.docDefaults?.sizeHalfPoints).toBe(20)
  })

  it('an explicit docDefaults size wins over the 10 pt built-in', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: BODY,
        stylesXml: stylesXml('<w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault>'),
      }),
    )
    expect(doc.docDefaults?.asciiFont).toBe('Times New Roman')
    expect(doc.docDefaults?.sizeHalfPoints).toBe(24)
  })

  it('rPr without rFonts, no theme: same fallback', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: BODY,
        stylesXml: stylesXml('<w:rPrDefault><w:rPr><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>'),
      }),
    )
    expect(doc.docDefaults?.asciiFont).toBe('Times New Roman')
  })

  it('an explicit ascii face wins', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: BODY,
        stylesXml: stylesXml(
          '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:rPrDefault>',
        ),
      }),
    )
    expect(doc.docDefaults?.asciiFont).toBe('Arial')
  })

  it('a theme part does not change it: the theme body face needs a reference', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: BODY,
        stylesXml: stylesXml('<w:rPrDefault/>'),
        extraParts: [THEME_PART],
      }),
    )
    expect(doc.docDefaults?.asciiFont).toBe('Times New Roman')
    expect(doc.docDefaults?.sizeHalfPoints).toBe(20)
  })

  it('rPr with a size and an eastAsia-only rFonts under a theme part', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: BODY,
        stylesXml: stylesXml(
          '<w:rPrDefault><w:rPr><w:rFonts w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>' +
            '<w:sz w:val="24"/></w:rPr></w:rPrDefault>',
        ),
        extraParts: [THEME_PART],
      }),
    )
    expect(doc.docDefaults?.asciiFont).toBe('Times New Roman')
    expect(doc.docDefaults?.sizeHalfPoints).toBe(24)
  })

  it('a Latin theme reference under a theme part takes the theme body face', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: BODY,
        stylesXml: stylesXml(
          '<w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/></w:rPr></w:rPrDefault>',
        ),
        extraParts: [THEME_PART],
      }),
    )
    expect(doc.docDefaults?.asciiFont).toBe('Calibri')
  })

  it("no rPrDefault element: Word's own defaults, the theme body face at 12 pt", async () => {
    const themed = await parseDocx(
      await buildDocx({ bodyXml: BODY, stylesXml: stylesXml(''), extraParts: [THEME_PART] }),
    )
    expect(themed.docDefaults?.asciiFont).toBe('Calibri')
    expect(themed.docDefaults?.sizeHalfPoints).toBe(24)
    expect(themed.docDefaults?.sizeCsHalfPoints).toBe(24)
    const themeless = await parseDocx(await buildDocx({ bodyXml: BODY, stylesXml: stylesXml('') }))
    expect(themeless.docDefaults?.asciiFont).toBe('Aptos')
    expect(themeless.docDefaults?.eastAsiaFont).toBe('DengXian')
    expect(themeless.docDefaults?.sizeHalfPoints).toBe(24)
  })
})

describe('theme references without a theme part', () => {
  const THEMED =
    '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>'
  const settings = (lang: string) => ({
    path: 'word/settings.xml',
    xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${NS}>${lang}</w:settings>`,
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
  })

  it("resolve against Word's own theme and drop the literal names", async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: BODY,
        stylesXml: stylesXml(
          '<w:rPrDefault><w:rPr><w:sz w:val="21"/>' +
            THEMED.replace('/>', ' w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="SimSun"/>') +
            '</w:rPr></w:rPrDefault>',
        ),
      }),
    )
    expect(doc.docDefaults?.asciiFont).toBe('Aptos')
    expect(doc.docDefaults?.eastAsiaFont).toBe('DengXian')
    expect(doc.docDefaults?.sizeHalfPoints).toBe(21)
    expect(doc.themeFonts ?? null).toBeNull()
  })

  it('follow themeFontLang for the East Asian slot', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: BODY,
        stylesXml: stylesXml(`<w:rPrDefault><w:rPr>${THEMED}</w:rPr></w:rPrDefault>`),
        extraParts: [settings('<w:themeFontLang w:val="en-US" w:eastAsia="ja-JP"/>')],
      }),
    )
    expect(doc.docDefaults?.asciiFont).toBe('Aptos')
    expect(doc.docDefaults?.eastAsiaFont).toBe('Yu Mincho')
  })

  it('keep themeFontLang when a style or theme edit is previewed', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: BODY,
        stylesXml: stylesXml(`<w:rPrDefault><w:rPr>${THEMED}</w:rPr></w:rPrDefault>`),
        extraParts: [settings('<w:themeFontLang w:val="en-US" w:eastAsia="ko-KR"/>')],
      }),
    )
    expect(doc.themeFonts ?? null).toBeNull()
    expect(doc.docDefaults?.eastAsiaFont).toBe('Malgun Gothic')
    const styled = await previewFontSettings(doc, [{ styleId: 'Normal', rPr: { bold: true } }])
    expect(styled.docDefaults?.eastAsiaFont).toBe('Malgun Gothic')
    expect(styled.themeFonts).toBeNull()
    const themed = await previewFontSettings(doc, [], undefined, {
      fonts: { major: 'Georgia', minor: 'Verdana' },
    })
    expect(themed.docDefaults?.asciiFont).toBe('Verdana')
    expect(themed.themeFonts?.eaLang).toBe('ko-KR')
  })

  it('resolve the heading slots of a run', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:r><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia"/></w:rPr><w:t>Heading run</w:t></w:r></w:p>',
        stylesXml: stylesXml(`<w:rPrDefault><w:rPr>${THEMED}</w:rPr></w:rPrDefault>`),
      }),
    )
    const run = doc.blocks[0].runs![0]
    expect(run.fontAscii ?? run.font).toBe('Aptos Display')
  })
})
