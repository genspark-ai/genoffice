import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx } from '@genoffice/docx-engine'
import { convertRtfToDocx, LegacyDocError } from '../src/index'
import { pictureHash } from '../src/rtf/convert'

const bytesOf = (text: string): Uint8Array => new Uint8Array(Buffer.from(text, 'latin1'))

interface Converted {
  warnings: string[]
  docx: Uint8Array
  part(name: string): Promise<string>
  names: string[]
}

async function convert(rtf: string | Uint8Array): Promise<Converted> {
  const { docx, warnings } = await convertRtfToDocx(typeof rtf === 'string' ? bytesOf(rtf) : rtf)
  const zip = await JSZip.loadAsync(docx)
  return {
    warnings,
    docx,
    names: Object.keys(zip.files),
    part: async (name) => (await zip.file(name)?.async('string')) ?? '',
  }
}

async function bodyXml(rtf: string): Promise<string> {
  const xml = await (await convert(rtf)).part('word/document.xml')
  return xml.slice(xml.indexOf('<w:body>'))
}

const paragraphsIn = (xml: string): string[] => xml.match(/<w:p>.*?<\/w:p>|<w:p\/>/g) ?? []
const textIn = (xml: string): string =>
  [...xml.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((found) => found[1]).join('')

const PNG_BYTES = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  'base64',
)
const PNG_HEX = PNG_BYTES.toString('hex')

describe('convertRtfToDocx: text and character formatting', () => {
  it('writes a document Word-compatible readers parse', async () => {
    const { docx, warnings } = await convert('{\\rtf1\\ansi Hello\\par World\\par}')
    expect(warnings).toEqual([])
    const parsed = await parseDocx(docx)
    expect(
      parsed.blocks
        .filter((block) => block.type === 'paragraph')
        .map((block) =>
          'runs' in block ? (block.runs ?? []).map((run) => run.text).join('') : '',
        ),
    ).toEqual(['Hello', 'World'])
  })

  it('gives text the RTF default size and the default font', async () => {
    const xml = await bodyXml('{\\rtf1\\deff0{\\fonttbl{\\f0 Georgia;}}plain}')
    expect(xml).toContain('<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>')
    expect(xml).toContain('<w:sz w:val="24"/>')
  })

  it('maps the character properties', async () => {
    const xml = await bodyXml(
      '{\\rtf1{\\colortbl;\\red255\\green0\\blue0;\\red255\\green255\\blue0;}' +
        '{\\b bold}{\\i italic}{\\ul under}{\\uldb double}{\\strike struck}{\\super up}{\\sub down}' +
        '{\\fs40 big}{\\cf1 red}{\\highlight2 marked}{\\caps capital}{\\scaps small}{\\v hidden}' +
        '{\\expndtw20 wide}{\\charscalex150 scaled}{\\up6 raised}{\\dn4 lowered}' +
        '{\\b\\b0 plain}{\\ul\\ulnone plain2}{\\super\\nosupersub plain3}}',
    )
    const run = (text: string): string =>
      xml.match(new RegExp(`<w:r>(?:(?!</w:r>).)*<w:t[^>]*>${text}</w:t></w:r>`))?.[0] ?? ''
    expect(run('bold')).toContain('<w:b/>')
    expect(run('italic')).toContain('<w:i/>')
    expect(run('under')).toContain('<w:u w:val="single"/>')
    expect(run('double')).toContain('<w:u ')
    expect(run('struck')).toContain('<w:strike/>')
    expect(run('up')).toContain('<w:vertAlign w:val="superscript"/>')
    expect(run('down')).toContain('<w:vertAlign w:val="subscript"/>')
    expect(run('big')).toContain('<w:sz w:val="40"/>')
    expect(run('red')).toContain('<w:color w:val="FF0000"/>')
    expect(run('marked')).toContain('<w:highlight w:val="yellow"/>')
    expect(run('capital')).toContain('<w:caps/>')
    expect(run('small')).toContain('<w:smallCaps/>')
    expect(run('hidden')).toContain('<w:vanish/>')
    expect(run('wide')).toContain('<w:spacing w:val="20"/>')
    expect(run('scaled')).toContain('<w:w w:val="150"/>')
    expect(run('raised')).toContain('<w:position w:val="6"/>')
    expect(run('lowered')).toContain('<w:position w:val="-4"/>')
    for (const text of ['plain', 'plain2', 'plain3']) {
      expect(run(text)).not.toContain('<w:b/>')
      expect(run(text)).not.toContain('<w:u ')
      expect(run(text)).not.toContain('vertAlign')
    }
  })

  it('names the East Asian font beside the Latin one', async () => {
    const xml = await bodyXml(
      '{\\rtf1\\ansi\\ansicpg936\\deff0{\\fonttbl{\\f0\\fcharset0 Times New Roman;}{\\f1\\fcharset134 SimSun;}}' +
        "\\loch\\af0\\hich\\af0\\dbch\\f1 \\'c4\\'e3\\'ba\\'c3}",
    )
    expect(xml).toContain('w:ascii="Times New Roman"')
    expect(xml).toContain('w:eastAsia="SimSun"')
    expect(textIn(xml)).toBe('\u4f60\u597d')
    const settings = await (
      await convert("{\\rtf1\\ansi\\ansicpg936 \\'c4\\'e3}")
    ).part('word/settings.xml')
    expect(settings).toContain('useFELayout')
  })

  it('drops characters XML cannot hold', async () => {
    const xml = await bodyXml("{\\rtf1 a\\'01b\\u57344?c\\u-10179?d}")
    expect(textIn(xml)).toBe('abcd')
  })
})

describe('convertRtfToDocx: paragraphs and styles', () => {
  it('maps the paragraph properties', async () => {
    const xml = await bodyXml(
      '{\\rtf1{\\colortbl;\\red0\\green0\\blue255;\\red200\\green200\\blue200;}' +
        '\\qc\\li720\\ri360\\fi-360\\sb120\\sa240\\sl360\\slmult1\\keep\\keepn\\pagebb' +
        '\\tqr\\tldot\\tx5000\\tqdec\\tx7000\\brdrb\\brdrs\\brdrw20\\brsp40\\brdrcf1\\cbpat2 one\\par' +
        '\\pard\\qj\\sl-300 two\\par\\pard\\qr three\\par}',
    )
    const [one, two, three] = paragraphsIn(xml)
    expect(one).toContain('<w:jc w:val="center"/>')
    expect(one).toMatch(/<w:ind [^>]*w:left="720"/)
    expect(one).toMatch(/<w:ind [^>]*w:right="360"/)
    expect(one).toMatch(/<w:ind [^>]*w:hanging="360"/)
    expect(one).toMatch(/<w:spacing [^>]*w:before="120"/)
    expect(one).toMatch(/<w:spacing [^>]*w:after="240"/)
    expect(one).toMatch(/<w:spacing [^>]*w:line="360" w:lineRule="auto"/)
    expect(one).toContain('<w:keepNext/>')
    expect(one).toContain('<w:keepLines/>')
    expect(one).toContain('<w:pageBreakBefore/>')
    expect(one).toContain('<w:tab w:val="right" w:pos="5000" w:leader="dot"/>')
    expect(one).toContain('<w:tab w:val="decimal" w:pos="7000"/>')
    expect(one).toMatch(/<w:bottom w:val="single" w:sz="8" w:space="2" w:color="0000FF"\/>/)
    expect(one).toMatch(/<w:shd [^>]*w:fill="C8C8C8"/)
    expect(two).toContain('<w:jc w:val="both"/>')
    expect(two).toMatch(/<w:spacing [^>]*w:line="300" w:lineRule="exact"/)
    expect(three).toContain('<w:jc w:val="right"/>')
  })

  it('maps a style the template has onto it, without letting its look through', async () => {
    const xml = await bodyXml(
      '{\\rtf1{\\stylesheet{\\s0 Normal;}{\\s1\\b\\fs32 heading 1;}}\\pard\\plain\\s1\\fs32 Title\\par' +
        '\\pard\\plain Body\\par}',
    )
    const [title, body] = paragraphsIn(xml)
    expect(title).toContain('<w:pStyle w:val="Heading1"/>')
    expect(title).toContain('<w:b w:val="0"/>')
    expect(title).toContain('<w:keepNext w:val="0"/>')
    expect(title).toContain('<w:sz w:val="32"/>')
    expect(body).not.toContain('pStyle')
  })

  it('writes the other styles of the stylesheet and refers to them', async () => {
    const converted = await convert(
      '{\\rtf1{\\stylesheet{\\s0 Normal;}{\\s15\\qc\\b\\fs28 Report Title;}{\\*\\cs16 \\additive\\i Term;}}' +
        '\\pard\\plain\\s15\\qc\\b\\fs28 Report\\par\\pard\\plain a {\\cs16\\i term} b\\par}',
    )
    const styles = await converted.part('word/styles.xml')
    const paragraphStyle = styles.match(
      /<w:style w:type="paragraph" w:styleId="(w97-\d+)"><w:name w:val="Report Title"\/>/,
    )
    const characterStyle = styles.match(
      /<w:style w:type="character" w:styleId="(w97-\d+)"><w:name w:val="Term"\/>/,
    )
    expect(paragraphStyle).not.toBeNull()
    expect(characterStyle).not.toBeNull()
    const xml = await converted.part('word/document.xml')
    expect(xml).toContain(`<w:pStyle w:val="${paragraphStyle![1]}"/>`)
    expect(xml).toContain(`<w:rStyle w:val="${characterStyle![1]}"/>`)
  })

  it('keeps an empty last paragraph and an empty document', async () => {
    expect(paragraphsIn(await bodyXml('{\\rtf1 a\\par\\par}'))).toHaveLength(2)
    expect(paragraphsIn(await bodyXml('{\\rtf1}'))).toHaveLength(1)
    expect(paragraphsIn(await bodyXml('{\\rtf1 a\\par b}'))).toHaveLength(2)
  })
})

describe('convertRtfToDocx: tables', () => {
  const TWO_ROWS =
    '{\\rtf1{\\colortbl;\\red255\\green0\\blue0;\\red230\\green230\\blue230;}' +
    '\\trowd\\trgaph100\\trhdr\\trrh400\\trqc' +
    '\\clbrdrt\\brdrs\\brdrw10\\clbrdrb\\brdrdb\\brdrw30\\brdrcf1\\clcbpat2\\clvertalc\\cellx2000' +
    '\\clbrdrl\\brdrnone\\cellx4000\\cellx6000' +
    '\\pard\\intbl A\\cell B\\cell C\\cell\\row' +
    '\\trowd\\trgaph100\\trkeep\\cellx4000\\cellx6000' +
    '\\pard\\intbl wide\\cell D\\cell\\row\\pard after\\par}'

  it('builds one grid for rows with different cell edges', async () => {
    const xml = await bodyXml(TWO_ROWS)
    expect(xml.match(/<w:gridCol /g)).toHaveLength(3)
    expect(xml).toContain('<w:gridCol w:w="2000"/>')
    const rows = xml.match(/<w:tr>.*?<\/w:tr>/g)!
    expect(rows).toHaveLength(2)
    expect(rows[0]!.match(/<w:tc>/g)).toHaveLength(3)
    expect(rows[1]!.match(/<w:tc>/g)).toHaveLength(2)
    expect(rows[1]).toContain('<w:gridSpan w:val="2"/>')
    expect(rows[1]).toContain('<w:tcW w:w="4000" w:type="dxa"/>')
  })

  it('keeps row and cell properties', async () => {
    const xml = await bodyXml(TWO_ROWS)
    const rows = xml.match(/<w:tr>.*?<\/w:tr>/g)!
    expect(rows[0]).toContain('<w:tblHeader/>')
    expect(rows[0]).toContain('<w:trHeight w:val="400" w:hRule="atLeast"/>')
    expect(rows[1]).toContain('<w:cantSplit/>')
    expect(xml).toContain('<w:jc w:val="center"/>')
    expect(xml).toMatch(
      /<w:tblCellMar><w:left w:w="100" w:type="dxa"\/><w:right w:w="100" w:type="dxa"\/>/,
    )
    const first = rows[0]!.match(/<w:tc>.*?<\/w:tc>/)![0]
    expect(first).toContain('<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>')
    expect(first).toContain('<w:bottom w:val="double" w:sz="12" w:space="0" w:color="FF0000"/>')
    expect(first).toMatch(/<w:shd [^>]*w:fill="E6E6E6"/)
    expect(first).toContain('<w:vAlign w:val="center"/>')
    expect(first).not.toContain('<w:left ')
  })

  it('folds horizontally merged cells and keeps vertical merges', async () => {
    const xml = await bodyXml(
      '{\\rtf1\\trowd\\clmgf\\cellx1000\\clmrg\\cellx2000\\clvmgf\\cellx3000\\pard\\intbl a\\cell\\cell v\\cell\\row' +
        '\\trowd\\cellx1000\\cellx2000\\clvmrg\\cellx3000\\pard\\intbl b\\cell c\\cell\\cell\\row}',
    )
    const rows = xml.match(/<w:tr>.*?<\/w:tr>/g)!
    expect(rows[0]!.match(/<w:tc>/g)).toHaveLength(2)
    expect(rows[0]).toContain('<w:gridSpan w:val="2"/>')
    expect(rows[0]).toContain('<w:vMerge w:val="restart"/>')
    expect(rows[1]!.match(/<w:tc>/g)).toHaveLength(3)
    expect(rows[1]).toContain('<w:vMerge/>')
  })

  it('nests a table inside a cell', async () => {
    const xml = await bodyXml(
      '{\\rtf1\\trowd\\cellx3000\\cellx6000\\pard\\intbl a\\cell ' +
        '\\pard\\intbl\\itap2 in1\\nestcell in2\\nestcell' +
        '{\\*\\nesttableprops\\trowd\\cellx1000\\cellx2000\\nestrow}{\\nonesttables\\par}' +
        '\\pard\\intbl b\\cell\\row}',
    )
    expect(xml.match(/<w:tbl>/g)).toHaveLength(2)
    expect(xml).toMatch(
      /<w:tc>(?:(?!<\/w:tc>).)*<w:tbl>.*in1.*in2.*<\/w:tbl><w:p>.*b.*<\/w:p><\/w:tc>/,
    )
  })

  it('ends the body with a paragraph after a final table', async () => {
    const xml = await bodyXml('{\\rtf1\\trowd\\cellx1000\\pard\\intbl a\\cell\\row}')
    expect(xml).toMatch(/<\/w:tbl><w:p>.*?<\/w:p><w:sectPr>|<\/w:tbl><w:p\/><w:sectPr>/)
  })

  it('floats a positioned table', async () => {
    const xml = await bodyXml(
      '{\\rtf1\\trowd\\tphmrg\\tpvpara\\tposx200\\tposy300\\tdfrmtxtLeft180\\cellx1000\\pard\\intbl a\\cell\\row}',
    )
    expect(xml).toMatch(/<w:tblpPr [^>]*w:horzAnchor="margin"[^>]*w:tblpX="200"[^>]*w:tblpY="300"/)
  })
})

describe('convertRtfToDocx: pictures', () => {
  it('writes hex and binary pictures with their goal size', async () => {
    const hex = await convert(
      `{\\rtf1 a{\\pict\\pngblip\\picw1\\pich1\\picwgoal1440\\pichgoal720\\picscalex50 ${PNG_HEX}}b}`,
    )
    expect(hex.names).toContain('word/media/image1.png')
    const xml = await hex.part('word/document.xml')
    expect(xml).toContain('<wp:extent cx="457200" cy="457200"/>')
    expect(textIn(xml)).toBe('ab')

    const head = bytesOf(
      `{\\rtf1 {\\pict\\pngblip\\picwgoal300\\pichgoal300\\bin${PNG_BYTES.length} `,
    )
    const binary = new Uint8Array(head.length + PNG_BYTES.length + 2)
    binary.set(head)
    binary.set(PNG_BYTES, head.length)
    binary.set(bytesOf('}}'), head.length + PNG_BYTES.length)
    const converted = await convert(binary)
    const zip = await JSZip.loadAsync(converted.docx)
    const stored = await zip.file('word/media/image1.png')!.async('uint8array')
    expect(Buffer.from(stored).equals(PNG_BYTES)).toBe(true)
  })

  it('takes the picture of \\shppict, not its older twin, and stores equal pictures once', async () => {
    const pict = `{\\pict\\pngblip\\picwgoal300\\pichgoal300 ${PNG_HEX}}`
    const converted = await convert(
      `{\\rtf1 {\\*\\shppict${pict}}{\\nonshppict{\\pict\\wmetafile8\\picwgoal300\\pichgoal300 0100}}\\par ${pict}\\par}`,
    )
    const xml = await converted.part('word/document.xml')
    expect(xml.match(/<w:drawing>/g)).toHaveLength(2)
    expect(converted.names.filter((name) => /^word\/media\/.+\./.test(name))).toEqual([
      'word/media/image1.png',
    ])
  })

  it('wraps a device-independent bitmap and a bare metafile so readers can open them', async () => {
    const dib = Buffer.alloc(40 + 4)
    dib.writeUInt32LE(40, 0)
    dib.writeInt32LE(1, 4)
    dib.writeInt32LE(1, 8)
    dib.writeUInt16LE(1, 12)
    dib.writeUInt16LE(24, 14)
    const converted = await convert(
      `{\\rtf1 {\\pict\\dibitmap0\\picwgoal300\\pichgoal300 ${dib.toString('hex')}}` +
        '{\\pict\\wmetafile8\\picw2540\\pich1270 010009000003}}',
    )
    const zip = await JSZip.loadAsync(converted.docx)
    const bmp = await zip.file('word/media/image1.bmp')!.async('uint8array')
    expect(String.fromCharCode(bmp[0]!, bmp[1]!)).toBe('BM')
    expect(Buffer.from(bmp).readUInt32LE(10)).toBe(54)
    const wmf = await zip.file('word/media/image2.wmf')!.async('uint8array')
    expect(Buffer.from(wmf).readUInt32LE(0)).toBe(0x9ac6cdd7)
    expect(await converted.part('word/document.xml')).toContain(
      '<wp:extent cx="914400" cy="457200"/>',
    )
  })

  it('leaves out a picture format it cannot convert and says so', async () => {
    const converted = await convert('{\\rtf1 a{\\pict\\macpict 0011}b}')
    expect(textIn(await converted.part('word/document.xml'))).toBe('ab')
    expect(converted.warnings).toHaveLength(1)
  })

  it('shows the result of an embedded object', async () => {
    const xml = await bodyXml(
      `{\\rtf1 {\\object\\objemb{\\*\\objclass Equation.3}{\\*\\objdata 0105}{\\result {\\pict\\pngblip\\picwgoal300\\pichgoal300 ${PNG_HEX}}}}}`,
    )
    expect(xml.match(/<w:drawing>/g)).toHaveLength(1)
  })
})

describe('convertRtfToDocx: sections, headers and fields', () => {
  it('writes the page setup of every section', async () => {
    const xml = await bodyXml(
      '{\\rtf1\\paperw11906\\paperh16838\\margl1000\\margr1100\\margt1200\\margb1300\\gutter100' +
        '\\sectd\\headery500\\footery600 one\\par\\sect' +
        '\\sectd\\lndscpsxn\\pgwsxn16838\\pghsxn11906\\cols2\\colsx400\\linebetcol\\sbknone\\pgnrestart\\pgnstarts5 two\\par}',
    )
    const sections = xml.match(/<w:sectPr>.*?<\/w:sectPr>/g)!
    expect(sections).toHaveLength(2)
    expect(sections[0]).toContain('<w:pgSz w:w="11906" w:h="16838"/>')
    expect(sections[0]).toContain(
      '<w:pgMar w:top="1200" w:right="1100" w:bottom="1300" w:left="1000" w:header="500" w:footer="600" w:gutter="100"/>',
    )
    expect(sections[1]).toContain('<w:type w:val="continuous"/>')
    expect(sections[1]).toContain('<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>')
    expect(sections[1]).toMatch(/<w:cols [^>]*w:num="2"[^>]*w:space="400"/)
    expect(sections[1]).toContain('<w:pgNumType w:start="5"/>')
    const [one, two] = paragraphsIn(xml)
    expect(one).toContain(sections[0])
    expect(textIn(one!)).toBe('one')
    expect(two).not.toContain('sectPr')
  })

  it('uses the RTF default page when the file names none', async () => {
    const xml = await bodyXml('{\\rtf1 a}')
    expect(xml).toContain('<w:pgSz w:w="12240" w:h="15840"/>')
    expect(xml).toMatch(/<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/)
  })

  it('writes header and footer stories with live page fields', async () => {
    const converted = await convert(
      '{\\rtf1\\titlepg{\\header Report {\\b title}\\par}' +
        '{\\footer Page {\\field{\\*\\fldinst PAGE}{\\fldrslt 1}} of {\\field{\\*\\fldinst{ NUMPAGES }}{\\fldrslt 9}}\\par}' +
        '{\\headerf {\\field{\\*\\fldinst HYPERLINK "http://example.com"}{\\fldrslt Cover}}\\par}body\\par}',
    )
    const header = await converted.part('word/header1.xml')
    expect(textIn(header)).toBe('Report title')
    expect(header).toContain('<w:b/>')
    const footer = await converted.part('word/footer1.xml')
    expect(footer).toContain('<w:instrText xml:space="preserve"> PAGE </w:instrText>')
    expect(footer).toContain('<w:instrText xml:space="preserve"> NUMPAGES </w:instrText>')
    expect(textIn(footer)).toBe('Page 1 of 9')
    const first = await converted.part('word/header2.xml')
    expect(textIn(first)).toBe('Cover')
    expect(first).not.toContain('w:hyperlink')
    const xml = await converted.part('word/document.xml')
    expect(xml).toContain('<w:headerReference w:type="default"')
    expect(xml).toContain('<w:headerReference w:type="first"')
    expect(xml).toContain('<w:footerReference w:type="default"')
    expect(xml).toContain('<w:titlePg/>')
    expect(textIn(xml)).toBe('body')
  })

  it('turns a HYPERLINK field into a link and keeps other field results as text', async () => {
    const converted = await convert(
      '{\\rtf1 see {\\field{\\*\\fldinst{HYPERLINK "http://example.com/a?b=1&c=2" }}{\\fldrslt{\\ul\\cf2 the site}}} ' +
        'and {\\field{\\*\\fldinst HYPERLINK \\\\l "mark"}{\\fldrslt inside}} ' +
        'on {\\field{\\*\\fldinst DATE \\\\@ "d MMM"}{\\fldrslt 3 May}}, page {\\field{\\*\\fldinst PAGE}{\\fldrslt 4}}{\\chpgn}\\par}',
    )
    const xml = await converted.part('word/document.xml')
    expect(xml).toMatch(/<w:hyperlink r:id="rId\d+"[^>]*>(?:(?!<\/w:hyperlink>).)*the site/)
    expect(xml.match(/<w:hyperlink /g)).toHaveLength(1)
    expect(await converted.part('word/_rels/document.xml.rels')).toContain(
      'Target="http://example.com/a?b=1&amp;c=2" TargetMode="External"',
    )
    expect(textIn(xml)).toBe('see the site and inside on 3 May, page 4')
    expect(xml.match(/<w:instrText[^>]*> PAGE <\/w:instrText>/g)).toHaveLength(2)
  })
})

describe('convertRtfToDocx: lists and notes', () => {
  const LIST_TABLES =
    '{\\fonttbl{\\f0 Arial;}{\\f3\\fcharset2 Symbol;}}' +
    "{\\*\\listtable{\\list\\listtemplateid1{\\listlevel\\levelnfc23\\leveljc0\\levelstartat1\\levelfollow0{\\leveltext\\'01\\u-3913 ?;}{\\levelnumbers;}\\f3\\fi-360\\li720}{\\listname ;}\\listid10}" +
    "{\\list\\listtemplateid2{\\listlevel\\levelnfc0\\leveljc0\\levelstartat3\\levelfollow0{\\leveltext\\'02\\'00.;}{\\levelnumbers\\'01;}\\fi-360\\li720}" +
    "{\\listlevel\\levelnfc4\\leveljc0\\levelstartat1\\levelfollow0{\\leveltext\\'04\\'00.\\'01);}{\\levelnumbers\\'01\\'03;}\\fi-360\\li1440}{\\listname ;}\\listid20}}" +
    '{\\*\\listoverridetable{\\listoverride\\listid10\\listoverridecount0\\ls1}{\\listoverride\\listid20\\listoverridecount0\\ls2}}'

  it('rebuilds real numbering from the list tables and drops the stored number text', async () => {
    const converted = await convert(
      `{\\rtf1${LIST_TABLES}` +
        "{\\listtext\\pard\\plain\\f3 \\'b7\\tab}\\pard\\ls1\\fi-360\\li720 dot\\par" +
        '{\\listtext\\pard\\plain 3.\\tab}\\pard\\ls2\\fi-360\\li720 three\\par' +
        '{\\listtext\\pard\\plain 3.a)\\tab}\\pard\\ls2\\ilvl1\\fi-360\\li1440 sub\\par\\pard plain\\par}',
    )
    const xml = await converted.part('word/document.xml')
    expect(textIn(xml)).toBe('dotthreesubplain')
    const [dot, three, sub, plain] = paragraphsIn(xml.slice(xml.indexOf('<w:body>')))
    expect(dot).toContain('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="101"/></w:numPr>')
    expect(three).toContain('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="102"/></w:numPr>')
    expect(sub).toContain('<w:numPr><w:ilvl w:val="1"/><w:numId w:val="102"/></w:numPr>')
    expect(plain).not.toContain('numPr')
    const numbering = await converted.part('word/numbering.xml')
    expect(numbering).toContain('<w:num w:numId="101">')
    expect(numbering).toContain('<w:numFmt w:val="bullet"/>')
    expect(numbering).toContain('<w:lvlText w:val="&#xF0B7;"/>')
    expect(numbering).toContain('w:ascii="Symbol"')
    expect(numbering).toContain('<w:start w:val="3"/><w:numFmt w:val="decimal"/>')
    expect(numbering).toContain('<w:lvlText w:val="%1."/>')
    expect(numbering).toContain('<w:numFmt w:val="lowerLetter"/>')
    expect(numbering).toContain('<w:lvlText w:val="%1.%2)"/>')
    expect(numbering).toMatch(/<w:ind w:left="1440" w:hanging="360"\/>/)
  })

  it('keeps the stored number as text when the file has no list tables', async () => {
    const xml = await bodyXml(
      '{\\rtf1{\\pntext 1.\\tab}{\\*\\pn\\pnlvlbody\\pnstart1\\pndec{\\pntxta.}}first\\par' +
        '{\\listtext 2.\\tab}\\ls7 second\\par}',
    )
    expect(xml).not.toContain('numPr')
    const [first, second] = paragraphsIn(xml)
    expect(textIn(first!)).toBe('1.first')
    expect(first).toContain('<w:tab/>')
    expect(textIn(second!)).toBe('2.second')
  })

  it('writes footnotes and endnotes with their references', async () => {
    const converted = await convert(
      '{\\rtf1 claim{\\super\\chftn}{\\footnote\\pard\\plain{\\super\\chftn} first {\\b note}\\par second line}' +
        ' more{\\super\\chftn}{\\footnote\\ftnalt\\pard\\plain{\\super\\chftn} at the end}\\par}',
    )
    const xml = await converted.part('word/document.xml')
    expect(xml).toContain('<w:footnoteReference w:id="1"/>')
    expect(xml).toContain('<w:endnoteReference w:id="1"/>')
    expect(textIn(xml)).toBe('claim more')
    const footnotes = await converted.part('word/footnotes.xml')
    expect(footnotes).toMatch(/<w:footnote w:id="1">.*<w:footnoteRef\/>.*first .*note.*second line/)
    expect(
      footnotes.match(/<w:footnote w:id="1">(.*?)<\/w:footnote>/)![1]!.match(/<w:p>/g),
    ).toHaveLength(2)
    const endnotes = await converted.part('word/endnotes.xml')
    expect(endnotes).toMatch(/<w:endnote w:id="1">.*at the end/)
    await parseDocx(converted.docx)
  })
})

describe('convertRtfToDocx: shapes and content it leaves out', () => {
  it('turns text box text into paragraphs after its anchor and takes a shape picture inline', async () => {
    const converted = await convert(
      '{\\rtf1 anchor {\\shp{\\*\\shpinst\\shpleft0\\shptop0{\\sp{\\sn shapeType}{\\sv 202}}' +
        '{\\shptxt\\pard\\plain boxed {\\b text}\\par\\par}}{\\shprslt{\\pard old drawing\\par}}}tail\\par' +
        `{\\shp{\\*\\shpinst{\\sp{\\sn pib}{\\sv {\\pict\\pngblip\\picwgoal300\\pichgoal300 ${PNG_HEX}}}}}}after\\par}`,
    )
    const xml = await converted.part('word/document.xml')
    const paragraphs = paragraphsIn(xml.slice(xml.indexOf('<w:body>')))
    expect(paragraphs.map(textIn)).toEqual(['anchor tail', 'boxed text', 'after'])
    expect(paragraphs[2]).toContain('<w:drawing>')
    expect(converted.warnings).toEqual(['text boxes were converted to ordinary paragraphs'])
  })

  it('drops deleted text, comments, bookmarks, equations and form fields, one warning per kind', async () => {
    const converted = await convert(
      '{\\rtf1 keep{\\deleted gone}{\\deleted gone2}{\\revised added}' +
        '{\\*\\bkmkstart mark}{\\*\\bkmkend mark}{\\*\\atnid AB}{\\*\\annotation a comment\\par}' +
        '{\\*\\atnid CD}{\\*\\annotation another\\par}{\\mmath{\\*\\moMath x}}' +
        '{\\field{\\*\\fldinst FORMTEXT {\\*\\formfield{\\fftype0}}}{\\fldrslt typed}}\\par}',
    )
    expect(textIn(await converted.part('word/document.xml'))).toBe('keepaddedtyped')
    expect([...converted.warnings].sort()).toEqual([
      'comments were not converted',
      'deleted text of tracked changes was dropped',
      'equations were not converted',
      'form fields were not converted',
    ])
  })
})

describe('convertRtfToDocx: content outside the body and inside cells', () => {
  it('keeps pictures and tables of a header, and writes its list numbers and links as text', async () => {
    const converted = await convert(
      "{\\rtf1{\\*\\listtable{\\list{\\listlevel\\levelnfc0{\\leveltext\\'02\\'00.;}}\\listid5}}" +
        '{\\*\\listoverridetable{\\listoverride\\listid5\\ls1}}' +
        `{\\header {\\pict\\pngblip\\picwgoal300\\pichgoal300 ${PNG_HEX}}logo\\par` +
        '{\\listtext 1.\\tab}\\ls1 item\\par\\pard' +
        '\\trowd\\cellx2000\\pard\\intbl cell\\cell\\row\\pard}body\\par}',
    )
    const header = await converted.part('word/header1.xml')
    expect(header).toContain('<w:drawing>')
    expect(header).toContain('<w:tbl>')
    expect(header).not.toContain('numPr')
    expect(textIn(header)).toBe('logo1.itemcell')
    expect(await converted.part('word/_rels/header1.xml.rels')).toContain('media/image1.png')
    await parseDocx(converted.docx)
  })

  it('keeps lists, pictures, links and notes that sit in a table cell', async () => {
    const converted = await convert(
      "{\\rtf1{\\*\\listtable{\\list{\\listlevel\\levelnfc0{\\leveltext\\'02\\'00.;}}\\listid5}}" +
        '{\\*\\listoverridetable{\\listoverride\\listid5\\ls1}}' +
        '\\trowd\\cellx3000\\cellx6000\\pard\\intbl\\ls1 item\\par\\pard\\intbl ' +
        `{\\pict\\pngblip\\picwgoal300\\pichgoal300 ${PNG_HEX}}\\cell ` +
        '{\\field{\\*\\fldinst HYPERLINK "http://example.com"}{\\fldrslt link}}' +
        '{\\footnote\\pard\\plain note}\\cell\\row}',
    )
    const xml = await converted.part('word/document.xml')
    const cells = xml.match(/<w:tc>.*?<\/w:tc>/g)!
    expect(cells[0]).toContain('<w:numId w:val="101"/>')
    expect(cells[0]).toContain('<w:drawing>')
    expect(cells[1]).toContain('<w:hyperlink ')
    expect(cells[1]).toContain('<w:footnoteReference w:id="1"/>')
    expect(await converted.part('word/footnotes.xml')).toContain('note')
    await parseDocx(converted.docx)
  })

  it('leaves a picture of a note out and says so', async () => {
    const converted = await convert(
      `{\\rtf1 a{\\footnote\\pard\\plain see {\\pict\\pngblip\\picwgoal300\\pichgoal300 ${PNG_HEX}}}\\par}`,
    )
    expect(converted.names.some((name) => name.startsWith('word/media/image'))).toBe(false)
    expect(converted.warnings).toEqual(['pictures in notes were not converted'])
  })
})

describe('convertRtfToDocx: malformed input', () => {
  it('raises the typed error for content it cannot read', async () => {
    await expect(convertRtfToDocx(bytesOf('<html></html>'))).rejects.toBeInstanceOf(LegacyDocError)
    await expect(
      convertRtfToDocx(bytesOf('{\\rtf1 ' + '{'.repeat(600) + '}'.repeat(600) + '}')),
    ).rejects.toMatchObject({ code: 'limits_exceeded' })
  })

  it('converts what a damaged file still holds', async () => {
    const cases = [
      '{\\rtf1 one\\par{\\b two',
      '{\\rtf1 one}}}} stray',
      "{\\rtf1 cut\\'4",
      '{\\rtf1\\trowd\\cellx1000\\intbl a\\cell b',
      '{\\rtf1\\trowd\\intbl no cell edges\\cell\\row}',
      '{\\rtf1\\trowd\\cellx500\\cellx400\\cellx-300\\intbl a\\cell b\\cell c\\cell d\\cell\\row}',
      '{\\rtf1{\\pict\\pngblip 0102}{\\pict}{\\pict\\dibitmap0 00}text}',
      '{\\rtf1\\ls99\\ilvl40 item\\par{\\field{\\fldrslt lone}}{\\fldrslt stray}{\\footnote}{\\header}}',
      '{\\rtf1{\\*\\listtable{\\list\\listid1}}{\\*\\listoverridetable{\\listoverride\\listid1\\ls1}}\\ls1 x\\par}',
      '{\\rtf1\\fs0\\cf99\\f77\\s55\\cs56\\highlight40 odd\\par\\sect\\sect\\sect}',
      '{\\rtf1\\u99999999999 \\bin5 ab}',
      '{\\rtf1\\nestcell\\nestrow\\row\\cell x\\par}',
    ]
    for (const rtf of cases) {
      const { docx } = await convertRtfToDocx(bytesOf(rtf))
      await parseDocx(docx)
    }
  })
})

describe('convertRtfToDocx: borders that follow a border the converter does not keep', () => {
  const titleBorder = '<w:bottom w:val="single" w:sz="12" w:space="1" w:color="auto"/>'

  it('leaves a paragraph border alone when a character border follows', async () => {
    const xml = await bodyXml(
      '{\\rtf1 \\pard\\brdrb\\brdrs\\brdrw30\\brsp20 Title {\\chbrdr\\brdrdb\\brdrw5 boxed}\\par}',
    )
    expect(xml).toContain(titleBorder)
  })

  it('leaves the border of an earlier paragraph alone when a page border follows', async () => {
    const xml = await bodyXml(
      '{\\rtf1 \\pard\\brdrb\\brdrs\\brdrw30\\brsp20 A\\par\\sect\\sectd\\pgbrdrt\\brdrdb\\brdrw5 \\pard B\\par}',
    )
    expect(xml).toContain(titleBorder)
  })

  it('leaves a style border alone when a table style follows', async () => {
    const converted = await convert(
      '{\\rtf1{\\stylesheet{\\s1\\brdrb\\brdrs\\brdrw30\\brsp20 MyTitle;}' +
        '{\\*\\ts11\\tsrowd\\trbrdrt\\brdrdb\\brdrw5 Table Grid;}}\\pard\\s1 A\\par}',
    )
    const styles = await converted.part('word/styles.xml')
    const style = /<w:style [^>]*><w:name w:val="MyTitle".*?<\/w:style>/.exec(styles)?.[0] ?? ''
    expect(style).toContain(titleBorder)
  })

  it('leaves a paragraph border alone when the next paragraph only names a border style', async () => {
    const xml = await bodyXml(
      '{\\rtf1 \\pard\\brdrb\\brdrs\\brdrw30\\brsp20 A\\par\\brdrbtw\\brdrdb\\brdrw5 B\\par}',
    )
    expect(paragraphsIn(xml)[0]).toContain(titleBorder)
  })
})

describe('convertRtfToDocx: values a .docx cannot hold', () => {
  const controls = "\\u0?\\'01\\'0b\\'0c\\u65534?\\u-10179?\\u57344?"

  it('writes font, style and list level names without control characters', async () => {
    const converted = await convert(
      `{\\rtf1{\\fonttbl{\\f0 Ar${controls}al;}}{\\stylesheet{\\s1 My${controls}ty;}}` +
        "{\\*\\listtable{\\list{\\listlevel\\levelnfc0{\\leveltext\\'04\\'00.\\'0b\\'0c;}}\\listid1}}" +
        '{\\*\\listoverridetable{\\listoverride\\listid1\\ls1}}\\pard\\s1\\ls1\\f0 a\\par}',
    )
    expect(await converted.part('word/fontTable.xml')).toContain('<w:font w:name="Aral">')
    expect(await converted.part('word/styles.xml')).toContain('<w:name w:val="Myty"/>')
    expect(await converted.part('word/document.xml')).toContain('w:ascii="Aral"')
    expect(await converted.part('word/numbering.xml')).toContain('<w:lvlText w:val="%1."/>')
    const unwritable = (code: number): boolean =>
      (code < 0x20 && code !== 0x09 && code !== 0x0a && code !== 0x0d) ||
      (code >= 0xe000 && code <= 0xe009) ||
      code >= 0xfffe
    for (const name of converted.names.filter((entry) => entry.endsWith('.xml'))) {
      const xml = await converted.part(name)
      expect([...xml].filter((char) => unwritable(char.charCodeAt(0)))).toEqual([])
    }
    await parseDocx(converted.docx)
  })

  it('names a symbol font in the font table and on the runs that use it', async () => {
    const converted = await convert(
      "{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}{\\f3\\fcharset2 Symbol;}}\\f0 a{\\f3 \\'b7}\\par}",
    )
    expect(await converted.part('word/fontTable.xml')).toContain('<w:font w:name="Symbol">')
    const xml = await converted.part('word/document.xml')
    expect(xml).toContain('w:ascii="Symbol"')
    expect(xml).toContain('\uf0b7')
  })

  it('brings numbers outside what Word accepts into range', async () => {
    const converted = await convert(
      '{\\rtf1\\paperw0\\paperh-5\\margl-99999\\deftab9999999999\\cols100\\colsx-5 ' +
        '\\pard\\fs9999999999\\charscalex9999\\expndtw-9999999999\\up9999999999' +
        '\\li-9999999999\\fi9999999999\\sb-5\\sa9999999999\\sl-9999999999\\tx-9999999999 a\\par' +
        '\\trowd\\trrh-9999999999\\trleft-9999999999\\trgaph9999999999\\clpadl-5\\cellx-5\\cellx9999999999' +
        '\\intbl a\\cell b\\cell\\row}',
    )
    const xml = await converted.part('word/document.xml')
    const numbers = [...xml.matchAll(/="(-?\d+)"/g)].map((found) => Number(found[1]))
    expect(Math.max(...numbers.map(Math.abs))).toBeLessThanOrEqual(31680)
    expect(xml).toContain('<w:sz w:val="3276"/>')
    expect(xml).toContain('<w:w w:val="600"/>')
    expect(xml).toMatch(/<w:pgSz w:w="1440" w:h="1440"/)
    expect(xml).toContain('w:num="45"')
    expect(xml).toMatch(/<w:cols [^>]*w:space="0"/)
    expect(xml).not.toMatch(/<w:(tcMar|tblCellMar)>.*?w:w="-/)
    const settings = await converted.part('word/settings.xml')
    expect(settings).toContain('<w:defaultTabStop w:val="31680"/>')
    await parseDocx(converted.docx)
  })

  it('starts a list level at zero when the file asks for less', async () => {
    const converted = await convert(
      "{\\rtf1{\\*\\listtable{\\list{\\listlevel\\levelnfc0\\levelstartat-3{\\leveltext\\'02\\'00.;}}\\listid1}}" +
        '{\\*\\listoverridetable{\\listoverride\\listid1\\ls1}}\\pard\\ls1 a\\par}',
    )
    const numbering = await converted.part('word/numbering.xml')
    expect(numbering).not.toContain('w:val="-3"')
    expect(numbering).toMatch(/<w:start w:val="0"\/>/)
  })
})

describe('convertRtfToDocx: input built to exhaust the converter', () => {
  it('writes a bounded number of tab stops however many the file sets', async () => {
    const stops = Array.from({ length: 2000 }, (_, index) => '\\tx' + (index + 1)).join('')
    const xml = await bodyXml('{\\rtf1 ' + stops + ' a\\par b\\par c\\par}')
    expect(xml.split('<w:tab ').length - 1).toBe(3 * 64)
  })

  it('hashes every byte of a picture', () => {
    const one = new Uint8Array(8192)
    const other = new Uint8Array(8192)
    other[8191] = 1
    expect(pictureHash(one)).not.toBe(pictureHash(other))
    expect(pictureHash(one)).toBe(pictureHash(new Uint8Array(8192)))
  })

  it('keeps pictures apart that differ in one late byte and shares equal ones', async () => {
    const picture = (last: number): string => {
      const bytes = new Uint8Array(4096)
      bytes.set(PNG_BYTES)
      bytes[4095] = last
      return (
        '{\\pict\\pngblip\\picwgoal100\\pichgoal100 ' + Buffer.from(bytes).toString('hex') + '}'
      )
    }
    const converted = await convert(
      '{\\rtf1 ' + picture(1) + picture(2) + picture(1) + picture(3) + '\\par}',
    )
    expect(converted.names.filter((name) => /^word\/media\/./.test(name))).toHaveLength(3)
  })

  it('reads picture data whose lines have a control word between them', async () => {
    const half = PNG_HEX.length >> 1
    const split =
      PNG_HEX.slice(0, half).replace(/(.{16})/g, '$1\r\n') + '\\picw1 ' + PNG_HEX.slice(half)
    const converted = await convert(
      '{\\rtf1 {\\pict\\pngblip\\picwgoal100\\pichgoal100 ' + split + '}\\par}',
    )
    const media = converted.names.find((name) => /^word\/media\/./.test(name))!
    const zip = await JSZip.loadAsync(converted.docx)
    expect(Buffer.from(await zip.file(media)!.async('uint8array')).equals(PNG_BYTES)).toBe(true)
  })

  it('converts a table with more rows than a call takes arguments', async () => {
    const rows = '\\trowd\\cellx1000\\intbl a\\cell\\row'.repeat(130000)
    const { docx } = await convertRtfToDocx(bytesOf('{\\rtf1 ' + rows + '}'))
    expect(docx.length).toBeGreaterThan(0)
  }, 60000)
})

describe('convertRtfToDocx: direction and list number size', () => {
  it('writes a right-to-left paragraph with its side of the page and its runs', async () => {
    const xml = await bodyXml(
      '{\\rtf1\\pard\\rtlpar\\qr\\rtlch one\\par\\pard\\rtlpar\\ql\\rtlch two\\par\\pard\\rtlpar\\rtlch three\\par\\pard\\ltrpar\\qr\\ltrch four\\par}',
    )
    const [one, two, three, four] = paragraphsIn(xml)
    // w:jc is counted from the starting side of a right-to-left paragraph
    expect(one).toContain('<w:bidi/>')
    expect(one).toContain('<w:jc w:val="left"/>')
    expect(one).toContain('<w:rtl/>')
    expect(two).toContain('<w:jc w:val="right"/>')
    expect(three).toContain('<w:bidi/>')
    expect(three).not.toContain('<w:jc')
    expect(four).not.toContain('<w:bidi')
    expect(four).toContain('<w:jc w:val="right"/>')
    expect(four).not.toContain('<w:rtl')
  })

  it('writes the size a list level gives its number, and none when it gives none', async () => {
    const list = (level: string): string =>
      `{\\rtf1{\\*\\listtable{\\list{\\listlevel\\levelnfc0{\\leveltext\\'02\\'00.;}${level}}\\listid5}}` +
      '{\\*\\listoverridetable{\\listoverride\\listid5\\ls1}}\\ls1 item\\par}'
    const sized = await (await convert(list('\\fs40'))).part('word/numbering.xml')
    expect(sized).toContain('<w:sz w:val="40"/>')
    const plain = await (await convert(list('\\b'))).part('word/numbering.xml')
    expect(plain).not.toContain('<w:sz ')
    const nested = await (await convert(list('{\\fs40 }\\b'))).part('word/numbering.xml')
    expect(nested).not.toContain('<w:sz ')
    const reset = await (await convert(list('\\fs40\\plain\\b'))).part('word/numbering.xml')
    expect(reset).not.toContain('<w:sz ')
  })

  it('gives a style no direction, so a left-to-right run under a right-to-left style stays so', async () => {
    const converted = await convert(
      '{\\rtf1{\\stylesheet{\\s1\\rtlch Body RTL;}}\\pard\\s1\\rtlpar\\rtlch one{\\ltrch two}\\par}',
    )
    const styles = await converted.part('word/styles.xml')
    expect(styles).toContain('Body RTL')
    expect(styles).not.toContain('<w:rtl')
    const runs = (await converted.part('word/document.xml')).match(/<w:r>.*?<\/w:r>/g)!
    expect(runs.map((run) => run.includes('<w:rtl/>'))).toEqual([true, false])
  })
})
