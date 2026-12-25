import { describe, expect, it } from 'vitest'
import { LegacyDocError } from '../src/errors'
import type { BlockDraft, ParaDraft } from '../src/rtf/model'
import { readRtf } from '../src/rtf/reader'
import { RtfTokenizer, type RtfToken } from '../src/rtf/tokenizer'

const bytesOf = (text: string): Uint8Array => new Uint8Array(Buffer.from(text, 'latin1'))

function tokensOf(text: string): RtfToken[] {
  const tokenizer = new RtfTokenizer(bytesOf(text))
  const out: RtfToken[] = []
  for (let token = tokenizer.next(); token; token = tokenizer.next()) out.push(token)
  return out
}

function paragraphsOf(blocks: BlockDraft[]): ParaDraft[] {
  return blocks.flatMap((block) => (block.kind === 'paragraph' ? [block.paragraph] : []))
}

const textOf = (paragraph: ParaDraft): string => paragraph.runs.map((run) => run.text).join('')

function bodyText(rtf: string): string[] {
  return paragraphsOf(readRtf(bytesOf(rtf)).blocks).map(textOf)
}

describe('RTF tokenizer', () => {
  it('reads groups, control words with parameters, symbols and hex bytes', () => {
    const source = "{\\rtf1\\li-720 a\\'e9\\~b}"
    const tokens = tokensOf(source)
    expect(tokens.map((token) => token.type)).toEqual([
      'open',
      'word',
      'word',
      'text',
      'hex',
      'symbol',
      'text',
      'close',
    ])
    expect(tokens[1]).toEqual({ type: 'word', name: 'rtf', param: 1 })
    expect(tokens[2]).toEqual({ type: 'word', name: 'li', param: -720 })
    expect(tokens[4]).toEqual({ type: 'hex', byte: 0xe9 })
    expect(tokens[5]).toEqual({ type: 'symbol', char: '~' })
  })

  it('ignores line ends, and reads an escaped line end as a paragraph mark', () => {
    expect(bodyText('{\\rtf1 one\r\ntwo\\\r\nthree}')).toEqual(['onetwo', 'three'])
  })

  it('hands a \\bin payload over as raw bytes, braces included', () => {
    const tokens = tokensOf('{\\bin3 }{x}')
    expect(tokens.map((token) => token.type)).toEqual(['open', 'bin', 'close'])
    const bin = tokens[1] as { start: number; end: number }
    expect(bin.end - bin.start).toBe(3)
  })

  it('drops a hex escape that is cut short', () => {
    expect(bodyText("{\\rtf1 ab\\'4")).toEqual(['ab'])
    expect(bodyText("{\\rtf1 ab\\'zzc}")).toEqual(['abzzc'])
  })
})

describe('RTF text decoding', () => {
  it('decodes hex bytes by the document code page', () => {
    expect(bodyText("{\\rtf1\\ansi\\ansicpg1252 caf\\'e9 \\'80}")).toEqual(['caf\u00e9 \u20ac'])
    expect(bodyText("{\\rtf1\\ansi\\ansicpg1251 \\'cf\\'f0}")).toEqual(['\u041f\u0440'])
  })

  it('pairs double-byte characters across consecutive hex escapes', () => {
    expect(bodyText("{\\rtf1\\ansi\\ansicpg936 \\'c4\\'e3\\'ba\\'c3}")).toEqual(['\u4f60\u597d'])
    expect(bodyText("{\\rtf1\\ansi\\ansicpg932 \\'93\\'fa\\'96\\'7b}")).toEqual(['\u65e5\u672c'])
  })

  it('decodes by the charset of the run font', () => {
    const fonts =
      '{\\fonttbl{\\f0\\fcharset0 Arial;}{\\f1\\fcharset204 Arial Cyr;}{\\f2\\fcharset134 SimSun;}' +
      '{\\f3\\fcharset2 Symbol;}{\\f4\\fcharset161 Greek;}}'
    expect(
      bodyText(
        `{\\rtf1\\ansi\\ansicpg1252\\deff0${fonts}\\f1\\'cf\\f2\\'c4\\'e3\\f4\\'e1\\f0\\'e9\\f3\\'b7}`,
      ),
    ).toEqual(['\u041f\u4f60\u03b1\u00e9\uf0b7'])
  })

  it('reads a high-ANSI run of a Western font as Latin-1 in a double-byte document', () => {
    const fonts = '{\\fonttbl{\\f0\\fcharset0 Times;}{\\f13\\fcharset134 SimSun;}}'
    expect(
      bodyText(
        `{\\rtf1\\ansi\\ansicpg936\\deff0${fonts}\\loch\\af0\\dbch\\af13\\hich\\f0 ,\\'85\\loch\\f0 a}`,
      ),
    ).toEqual([',\u2026a'])
  })

  it('reads \\u and skips the fallback characters \\uc counts', () => {
    expect(bodyText('{\\rtf1 \\u8364?x}')).toEqual(['\u20acx'])
    expect(bodyText("{\\rtf1\\uc2 \\u20320\\'c4\\'e3x}")).toEqual(['\u4f60x'])
    expect(bodyText('{\\rtf1\\uc0 \\u8364 x}')).toEqual(['\u20acx'])
    expect(bodyText('{\\rtf1 \\u-10179?\\u-8704?}')).toEqual(['\ud83d\ude00'])
    expect(bodyText('{\\rtf1 {\\uc3 \\u8364abc}\\u8364?y}')).toEqual(['\u20ac\u20acy'])
  })

  it('takes the Unicode branch of \\upr', () => {
    expect(bodyText('{\\rtf1 a{\\upr{ansi}{\\*\\ud{\\u8364?}}}b}')).toEqual(['a\u20acb'])
  })

  it('maps the special characters', () => {
    expect(
      bodyText(
        '{\\rtf1 a\\tab b\\line c\\emdash d\\endash e\\lquote f\\rquote g\\ldblquote h\\rdblquote i' +
          '\\bullet j\\~k\\_l\\{m\\}n\\\\o\\page p\\column q}',
      ),
    ).toEqual([
      'a\tb\nc\u2014d\u2013e\u2018f\u2019g\u201ch\u201di\u2022j\u00a0k\u2011l{m}n\\o\fp\vq',
    ])
  })
})

describe('RTF destinations', () => {
  it('skips unknown ignorable destinations and document information', () => {
    expect(
      bodyText(
        '{\\rtf1{\\info{\\title Hidden}}{\\*\\unknowndest gone{nested}}{\\*\\generator X;}kept}',
      ),
    ).toEqual(['kept'])
  })

  it('reads the font, colour and style tables', () => {
    const doc = readRtf(
      bytesOf(
        '{\\rtf1\\deff1{\\fonttbl{\\f0\\froman\\fprq2{\\*\\panose 02020603050405020304}Times New Roman;}' +
          '{\\f1\\fswiss\\fcharset0 Arial{\\*\\falt Helvetica};}}' +
          '{\\colortbl;\\red255\\green0\\blue0;\\red0\\green128\\blue255;}' +
          '{\\stylesheet{\\s0 Normal;}{\\s1\\b\\fs32\\sb240 heading 1;}{\\*\\cs10 \\additive\\i Emphasis;}}x}',
      ),
    )
    expect(doc.defaultFont).toBe(1)
    expect(doc.fonts.get(0)).toMatchObject({
      name: 'Times New Roman',
      family: 'roman',
      pitch: 'variable',
    })
    expect(doc.fonts.get(1)).toMatchObject({ name: 'Arial', family: 'swiss', charset: 0 })
    expect(doc.colors).toEqual([undefined, 'FF0000', '0080FF'])
    expect(doc.styles.get(1)).toMatchObject({ kind: 'paragraph', name: 'heading 1' })
    expect(doc.styles.get(1)!.chp).toMatchObject({ bold: true, size: 32 })
    expect(doc.styles.get(1)!.pap.before).toBe(240)
    expect(doc.styles.get(10)).toMatchObject({ kind: 'character', name: 'Emphasis' })
  })

  it('scopes formatting to its group and resets it with \\plain and \\pard', () => {
    const doc = readRtf(bytesOf('{\\rtf1\\qc\\li300\\b a{\\i b}c\\plain d\\par\\pard e\\par}'))
    const [first, second] = paragraphsOf(doc.blocks)
    expect(first!.runs.map((run) => [run.text, run.chp.bold, run.chp.italic])).toEqual([
      ['a', true, undefined],
      ['b', true, true],
      ['c', true, undefined],
      ['d', undefined, undefined],
    ])
    expect(first!.pap).toMatchObject({ alignment: 'center', left: 300 })
    expect(second!.pap.alignment).toBeUndefined()
    expect(second!.pap.left).toBe(0)
  })

  it('builds rows, cells and nested tables', () => {
    const doc = readRtf(
      bytesOf(
        '{\\rtf1 before\\par\\trowd\\trgaph108\\cellx3000\\cellx6000' +
          '\\pard\\intbl a\\cell ' +
          '\\pard\\intbl\\itap2 in1\\nestcell in2\\nestcell' +
          '{\\*\\nesttableprops\\trowd\\cellx1000\\cellx2000\\nestrow}{\\nonesttables\\par}' +
          '\\pard\\intbl b\\cell\\row\\pard after\\par}',
      ),
    )
    expect(doc.blocks.map((block) => block.kind)).toEqual(['paragraph', 'table', 'paragraph'])
    const table = doc.blocks[1] as Extract<BlockDraft, { kind: 'table' }>
    expect(table.table.rows).toHaveLength(1)
    const row = table.table.rows[0]!
    expect(row.def.cells.map((cell) => cell.right)).toEqual([3000, 6000])
    expect(row.def.gap).toBe(108)
    expect(row.cells.map((cell) => cell.paragraphs.map(textOf))).toEqual([['a'], ['b']])
    const nested = row.cells[1]!.nested.get(0)!
    expect(nested).toHaveLength(1)
    expect(nested[0]!.rows[0]!.cells.map((cell) => cell.paragraphs.map(textOf))).toEqual([
      ['in1'],
      ['in2'],
    ])
    expect(nested[0]!.rows[0]!.def.cells.map((cell) => cell.right)).toEqual([1000, 2000])
  })

  it('reads sections with their page setup and header stories', () => {
    const doc = readRtf(
      bytesOf(
        '{\\rtf1\\paperw11906\\paperh16838\\margl1000\\margr1100\\margt1200\\margb1300' +
          '\\sectd\\titlepg{\\header Top\\par}{\\footerf First\\par}one\\par\\sect' +
          '\\sectd\\lndscpsxn\\pgwsxn16838\\pghsxn11906\\cols2\\colsx400\\sbknone two\\par}',
      ),
    )
    expect(doc.sections).toHaveLength(2)
    const [first, second] = doc.sections
    expect(first!.props).toMatchObject({
      pageWidth: 11906,
      pageHeight: 16838,
      left: 1000,
      right: 1100,
      top: 1200,
      bottom: 1300,
      titlePage: true,
    })
    expect(first!.endBlock).toBe(1)
    expect(paragraphsOf(first!.stories.oddHeader!).map(textOf)).toEqual(['Top'])
    expect(paragraphsOf(first!.stories.firstFooter!).map(textOf)).toEqual(['First'])
    expect(second!.props).toMatchObject({
      landscape: true,
      pageWidth: 16838,
      columns: 2,
      columnSpace: 400,
      breakType: 'continuous',
      titlePage: false,
      left: 1000,
    })
  })
})

describe('malformed RTF', () => {
  it('rejects content that is not RTF', () => {
    expect(() => readRtf(bytesOf('plain text'))).toThrow(LegacyDocError)
    expect(() => readRtf(new Uint8Array(0))).toThrow(LegacyDocError)
  })

  it('reads what an unclosed document holds', () => {
    expect(bodyText('{\\rtf1 one\\par{\\b two')).toEqual(['one', 'two'])
    expect(bodyText('{\\rtf1{\\fonttbl{\\f0 Ari')).toEqual([])
  })

  it('stops at a closing brace with no group left', () => {
    expect(bodyText('{\\rtf1 one}} two}')).toEqual(['one'])
  })

  it('refuses groups nested beyond the limit', () => {
    const deep = '{\\rtf1 ' + '{'.repeat(5000) + 'x' + '}'.repeat(5000) + '}'
    let caught: unknown
    try {
      readRtf(bytesOf(deep))
    } catch (error) {
      caught = error
    }
    expect(caught).toBeInstanceOf(LegacyDocError)
    expect((caught as LegacyDocError).code).toBe('limits_exceeded')
  })

  it('treats a control word named like an Object member as unknown', () => {
    expect(bodyText('{\\rtf1 a\\constructor b\\toString c\\hasOwnProperty1 d}')).toEqual(['abcd'])
  })

  it('keeps table text when the row never ends', () => {
    const doc = readRtf(bytesOf('{\\rtf1\\trowd\\cellx1000\\intbl a\\cell b'))
    expect(doc.blocks.map((block) => block.kind)).toEqual(['table', 'paragraph'])
    expect(paragraphsOf(doc.blocks).map(textOf)).toEqual(['b'])
  })
})

describe('RTF input built to exhaust the reader', () => {
  it('reads a run of escapes that hold no byte without recursing', () => {
    expect(tokensOf('{' + "\\'".repeat(20000) + '}').map((token) => token.type)).toEqual([
      'open',
      'close',
    ])
    expect(bodyText("{\\rtf1 a\\'\\'\\'zzb\\par}")).toEqual(['azzb'])
  })

  it('holds a numeric parameter within 32 bits', () => {
    expect(tokensOf('\\li9999999999\\fi-9999999999 ')).toEqual([
      { type: 'word', name: 'li', param: 2147483647 },
      { type: 'word', name: 'fi', param: -2147483647 },
    ])
  })

  it('makes one table of a nesting depth nothing led up to', () => {
    for (const depth of [50, 1000, 4000000]) {
      const doc = readRtf(bytesOf(`{\\rtf1 \\itap${depth} x\\par\\pard y\\par}`))
      expect(doc.blocks.map((block) => block.kind)).toEqual(['table', 'paragraph'])
      const first = doc.blocks[0]!
      if (first.kind !== 'table') throw new Error('expected a table')
      expect(first.table.rows).toHaveLength(1)
      const cell = first.table.rows[0]!.cells[0]!
      expect(cell.paragraphs.map(textOf)).toEqual(['x'])
      expect(cell.nested.size).toBe(0)
    }
  })

  it('bounds the depth a nested cell or row mark is read at', () => {
    const doc = readRtf(
      bytesOf(
        '{\\rtf1 \\trowd\\cellx1000\\intbl\\itap1000 x\\nestcell\\nestrow\\itap1 y\\cell\\row}',
      ),
    )
    expect(doc.blocks.map((block) => block.kind)).toEqual(['table'])
    const outer = doc.blocks[0]!
    if (outer.kind !== 'table') throw new Error('expected a table')
    const cell = outer.table.rows[0]!.cells[0]!
    expect(cell.paragraphs.map(textOf)).toEqual(['y'])
    const inner = [...cell.nested.values()].flat()
    expect(inner).toHaveLength(1)
    expect(inner[0]!.rows[0]!.cells[0]!.nested.size).toBe(0)
  })

  it('keeps a table nested in a cell whose own text comes after it', () => {
    const doc = readRtf(
      bytesOf(
        '{\\rtf1 \\trowd\\cellx3000\\pard\\intbl\\itap2 in\\nestcell' +
          '{\\*\\nesttableprops\\trowd\\cellx1000\\nestrow}\\pard\\intbl after\\cell\\row}',
      ),
    )
    const outer = doc.blocks[0]!
    if (outer.kind !== 'table') throw new Error('expected a table')
    const cell = outer.table.rows[0]!.cells[0]!
    expect(cell.paragraphs.map(textOf)).toEqual(['after'])
    expect([...cell.nested.values()].flat()).toHaveLength(1)
  })

  it('keeps one tab stop per position and no more than a paragraph can use', () => {
    const repeated = paragraphsOf(
      readRtf(bytesOf('{\\rtf1 ' + '\\tx1'.repeat(20000) + ' a\\par}')).blocks,
    )
    expect(repeated[0]!.pap.tabs).toEqual([{ position: 1, alignment: 'left' }])
    const distinct = Array.from({ length: 500 }, (_, index) => '\\tx' + (index + 1) * 10).join('')
    const many = paragraphsOf(readRtf(bytesOf('{\\rtf1 ' + distinct + ' a\\par b\\par}')).blocks)
    expect(many[0]!.pap.tabs).toHaveLength(64)
    expect(many[1]!.pap.tabs).toBe(many[0]!.pap.tabs)
  })

  it('reads a text box or a cell with more paragraphs than a call takes arguments', () => {
    const paragraphs = 'a\\par '.repeat(130000)
    const box = readRtf(bytesOf('{\\rtf1 {\\shp{\\shptxt ' + paragraphs + '}}x\\par}'))
    expect(box.blocks).toHaveLength(130001)
  })
})

describe('RTF state that outlives what it described', () => {
  it('decodes the name of a symbol font as text', () => {
    const doc = readRtf(
      bytesOf(
        '{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}{\\f3\\fcharset2 Symbol;}{\\f4\\fnil\\fcharset2 Wingdings 2;}}x}',
      ),
    )
    expect(doc.fonts.get(3)!.name).toBe('Symbol')
    expect(doc.fonts.get(4)!.name).toBe('Wingdings 2')
  })

  it('counts a control word or symbol after \\u as the fallback character', () => {
    expect(bodyText('{\\rtf1\\uc1 a\\u8364\\tab h\\par}')).toEqual(['a\u20ach'])
    expect(bodyText('{\\rtf1\\uc1 a\\u8364\\{h\\par}')).toEqual(['a\u20ach'])
    expect(bodyText('{\\rtf1\\uc2 a\\u8364\\tab ?h\\par}')).toEqual(['a\u20ach'])
    expect(bodyText('{\\rtf1\\uc1 a\\u-10179\\u-8704?h\\par}')).toEqual(['a\ud83d\ude00h'])
    expect(bodyText('{\\rtf1\\uc1 a{\\u8364}\\tab h\\par}')).toEqual(['a\u20ac\th'])
  })

  it('gives a row the cells defined up to its own row mark', () => {
    const doc = readRtf(
      bytesOf(
        '{\\rtf1 \\trowd\\cellx1000\\cellx2000\\intbl a\\cell b\\cell\\row ' +
          '\\cellx1500\\cellx3000\\intbl c\\cell d\\cell\\row ' +
          '\\intbl e\\cell f\\cell\\row}',
      ),
    )
    const block = doc.blocks[0]!
    if (block.kind !== 'table') throw new Error('expected a table')
    expect(block.table.rows.map((row) => row.def.cells.map((cell) => cell.right))).toEqual([
      [1000, 2000],
      [1500, 3000],
      [1500, 3000],
    ])
  })

  it('goes on with the row around a note that holds a table of its own', () => {
    const doc = readRtf(
      bytesOf(
        '{\\rtf1 \\trowd\\cellx1000\\cellx2000\\intbl a\\cell' +
          '{\\footnote\\pard n\\par\\trowd\\cellx500\\intbl q\\cell\\row} b\\cell\\row}',
      ),
    )
    const block = doc.blocks[0]!
    if (block.kind !== 'table') throw new Error('expected a table')
    expect(block.table.rows[0]!.def.cells.map((cell) => cell.right)).toEqual([1000, 2000])
    const note = doc.notes[0]!.blocks.find((entry) => entry.kind === 'table')
    if (note?.kind !== 'table') throw new Error('expected a table in the note')
    expect(note.table.rows[0]!.def.cells.map((cell) => cell.right)).toEqual([500])
  })
})

describe('RTF behind a Unicode mark', () => {
  it('reads a file that starts with a UTF-8 mark', () => {
    const marked = Uint8Array.of(0xef, 0xbb, 0xbf, ...bytesOf('{\\rtf1 marked\\par}'))
    expect(paragraphsOf(readRtf(marked).blocks).map(textOf)).toEqual(['marked'])
  })

  it('reads a file saved as UTF-16 text, in either byte order', () => {
    const source = "{\\rtf1 wide \\'e9\\par}"
    for (const encoding of ['utf16le', 'utf16be'] as const) {
      const body = Buffer.from(source, 'utf16le')
      if (encoding === 'utf16be') body.swap16()
      const mark = encoding === 'utf16le' ? [0xff, 0xfe] : [0xfe, 0xff]
      const doc = readRtf(Uint8Array.of(...mark, ...body))
      expect(paragraphsOf(doc.blocks).map(textOf)).toEqual(['wide \u00e9'])
    }
  })
})

describe('RTF border words and the group they are in', () => {
  it('leaves the border outside a group as it was when the group changes it', () => {
    const doc = readRtf(
      bytesOf('{\\rtf1\\pard\\brdrt\\brdrs\\brdrw10 {\\brdrw90 inner\\par}outer\\par}'),
    )
    const [inner, outer] = paragraphsOf(doc.blocks)
    expect(inner!.pap.borders.top!.width).toBe(90)
    expect(outer!.pap.borders.top!.width).toBe(10)
  })

  it('goes on describing the same border after a group that described another', () => {
    const doc = readRtf(
      bytesOf('{\\rtf1\\pard\\brdrb\\brdrs{\\chbrdr\\brdrdb\\brdrw60 x}\\brdrw20 text\\par}'),
    )
    const [paragraph] = paragraphsOf(doc.blocks)
    expect(paragraph!.pap.borders.bottom).toMatchObject({ style: 'single', width: 20 })
  })

  it('keeps the four sides of a box as one border', () => {
    const doc = readRtf(bytesOf('{\\rtf1\\pard\\box\\brdrs\\brdrw30 boxed\\par}'))
    const { borders } = paragraphsOf(doc.blocks)[0]!.pap
    expect([borders.top, borders.left, borders.bottom, borders.right].map((b) => b!.width)).toEqual(
      [30, 30, 30, 30],
    )
  })
})

describe('RTF direction and code pages', () => {
  it('reads the direction of a paragraph and of a run', () => {
    const doc = readRtf(
      bytesOf(
        '{\\rtf1\\pard\\rtlpar\\qr\\ltrch\\f0\\rtlch\\af1 rtl{\\ltrch ltr}\\par\\pard\\ltrpar\\ltrch plain\\par}',
      ),
    )
    const [first, second] = paragraphsOf(doc.blocks)
    expect(first!.pap).toMatchObject({ bidi: true, alignment: 'right' })
    expect(first!.runs.map((run) => [run.text, run.chp.rtl])).toEqual([
      ['rtl', true],
      ['ltr', undefined],
    ])
    expect(second!.pap.bidi).toBeUndefined()
    expect(second!.runs[0]!.chp.rtl).toBeUndefined()
  })

  it('takes the direction of a run back at \\plain', () => {
    const doc = readRtf(bytesOf('{\\rtf1\\pard\\rtlch one\\plain two\\par}'))
    const [paragraph] = paragraphsOf(doc.blocks)
    expect(paragraph!.runs.map((run) => [run.text, run.chp.rtl])).toEqual([
      ['one', true],
      ['two', undefined],
    ])
  })

  it('decodes Johab syllables, lone jamo, hanja and signs', () => {
    expect(
      bodyText(
        "{\\rtf1\\ansi\\ansicpg1361 \\'d0\\'65\\'8b\\'69 \\'88\\'41\\'84\\'61 \\'f3\\'e9\\'d9\\'e6\\par}",
      ),
    ).toEqual(['\ud55c\uae00 \u3131\u314f \u4e2d\u20ac'])
    expect(
      bodyText("{\\rtf1\\ansi{\\fonttbl{\\f1\\fcharset130 Johab;}}\\f1 \\'d0\\'65\\par}"),
    ).toEqual(['\ud55c'])
  })
})
