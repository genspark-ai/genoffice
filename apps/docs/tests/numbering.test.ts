import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Editor } from '@tiptap/core'
import { afterAll, describe, expect, it, vi } from 'vitest'
import { parseDocx, saveDocx, type NumberingDef, type StyleInfo } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  substituteBullet,
  markerFallbackFace,
  computeListMarkerInfos,
  computeListMarkers,
  formatNumber,
} from '../src/renderer/editor/numbering'

function def(
  partial: Partial<NumberingDef> & Pick<NumberingDef, 'numId' | 'levels'>,
): NumberingDef {
  return { abstractNumId: partial.numId, startOverrides: {}, ...partial }
}

const DECIMAL_3LVL = def({
  numId: '1',
  levels: {
    0: { numFmt: 'decimal', lvlText: '%1.', start: 1 },
    1: { numFmt: 'decimal', lvlText: '%1.%2', start: 1 },
    2: { numFmt: 'lowerLetter', lvlText: '%3)', start: 1 },
  },
})

const defs = (...list: NumberingDef[]) => new Map(list.map((d) => [d.numId, d]))

describe('formatNumber', () => {
  it('covers Word number formats', () => {
    expect(formatNumber(3, 'decimal')).toBe('3')
    expect(formatNumber(3, 'decimalZero')).toBe('03')
    expect(formatNumber(27, 'lowerLetter')).toBe('aa')
    expect(formatNumber(2, 'upperLetter')).toBe('B')
    expect(formatNumber(4, 'lowerRoman')).toBe('iv')
    expect(formatNumber(1949, 'upperRoman')).toBe('MCMXLIX')
    expect(formatNumber(12, 'chineseCountingThousand')).toBe('十二')
    expect(formatNumber(305, 'chineseCounting')).toBe('三百零五')
    expect(formatNumber(3, 'decimalEnclosedCircle')).toBe('③')
    expect(formatNumber(9, 'none')).toBe('')
  })
})

describe('computeListMarkers', () => {
  it('numbers multilevel lists and resets deeper levels', () => {
    const markers = computeListMarkers(
      [
        { numId: '1', ilvl: 0 },
        { numId: '1', ilvl: 1 },
        { numId: '1', ilvl: 1 },
        { numId: '1', ilvl: 2 },
        { numId: '1', ilvl: 0 },
        { numId: '1', ilvl: 1 },
      ],
      defs(DECIMAL_3LVL),
    )
    expect(markers).toEqual(['1.', '1.1', '1.2', 'a)', '2.', '2.1'])
  })

  it('a sub-level item instantiates untouched shallower levels at their start', () => {
    // Word: "1.1"-style items before any level-0 item consume the level-0
    // start value, so the first explicit level-0 item numbers as 2.
    const markers = computeListMarkers(
      [
        { numId: '1', ilvl: 1 },
        { numId: '1', ilvl: 1 },
        { numId: '1', ilvl: 0 },
        { numId: '1', ilvl: 1 },
        { numId: '1', ilvl: 0 },
      ],
      defs(DECIMAL_3LVL),
    )
    expect(markers).toEqual(['1.1', '1.2', '2.', '2.1', '3.'])
  })

  it('continues numbering across interleaved plain paragraphs', () => {
    const markers = computeListMarkers(
      [
        { numId: '1', ilvl: 0 },
        { numId: '1', ilvl: 0 },
      ],
      defs(DECIMAL_3LVL),
    )
    expect(markers).toEqual(['1.', '2.'])
  })

  it('applies start values and startOverride restarts', () => {
    const five = def({
      numId: '5',
      levels: { 0: { numFmt: 'decimal', lvlText: '%1.', start: 5 } },
    })
    const restart = def({
      numId: '6',
      abstractNumId: '5',
      levels: { 0: { numFmt: 'decimal', lvlText: '%1.', start: 5 } },
      startOverrides: { 0: 1 },
    })
    const markers = computeListMarkers(
      [
        { numId: '5', ilvl: 0 },
        { numId: '5', ilvl: 0 },
        { numId: '6', ilvl: 0 },
        { numId: '6', ilvl: 0 },
      ],
      defs(five, restart),
    )
    expect(markers).toEqual(['5.', '6.', '1.', '2.'])
  })

  it('shares counters across numIds of the same abstractNum', () => {
    const a = def({ numId: '1', abstractNumId: '9', levels: DECIMAL_3LVL.levels })
    const b = def({ numId: '2', abstractNumId: '9', levels: DECIMAL_3LVL.levels })
    const markers = computeListMarkers(
      [
        { numId: '1', ilvl: 0 },
        { numId: '2', ilvl: 0 },
      ],
      defs(a, b),
    )
    expect(markers).toEqual(['1.', '2.'])
  })

  it('maps bullet glyphs and falls back per level', () => {
    const bullets = def({
      numId: '3',
      levels: {
        0: { numFmt: 'bullet', lvlText: '', start: 1 },
        1: { numFmt: 'bullet', lvlText: 'o', start: 1 },
        2: { numFmt: 'bullet', lvlText: '', start: 1 },
      },
    })
    const markers = computeListMarkers(
      [
        { numId: '3', ilvl: 0 },
        { numId: '3', ilvl: 1 },
        { numId: '3', ilvl: 2 },
      ],
      defs(bullets),
    )
    expect(markers).toEqual(['•', '◦', '▪'])
  })

  it('returns null for unknown numIds and undefined levels', () => {
    const markers = computeListMarkers(
      [
        { numId: '99', ilvl: 0 },
        { numId: '1', ilvl: 7 },
        { numId: null, ilvl: 0 },
      ],
      defs(DECIMAL_3LVL),
    )
    expect(markers).toEqual([null, null, null])
  })

  it('renders data-marker on list items in the editor', async () => {
    const numberingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>' +
      '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>' +
      '</w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '</w:numbering>'
    const li = (ilvl: number, text: string) =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
    const source = await buildDocx({
      bodyXml: li(0, 'level one') + li(1, 'level two') + li(0, 'level one again'),
      numberingXml,
    })
    const parsed = await parseDocx(source)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const markers = Array.from(editor.view.dom.querySelectorAll('.doc-li')).map((el) =>
      el.getAttribute('data-marker'),
    )
    expect(markers).toEqual(['1.', '1.1', '2.'])
    editor.destroy()
  })

  it('decorates picture-bullet items with the image instead of the placeholder glyph', async () => {
    const numberingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml">' +
      '<w:numPicBullet w:numPicBulletId="0"><w:pict><v:shape><v:imagedata r:id="rId1"/></v:shape></w:pict></w:numPicBullet>' +
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\uF0B7"/><w:lvlPicBulletId w:val="0"/></w:lvl>' +
      '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\uF0B7"/><w:lvlPicBulletId w:val="9"/></w:lvl>' +
      '<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:suff w:val="space"/><w:lvlText w:val="\uF0B7"/><w:lvlPicBulletId w:val="0"/></w:lvl>' +
      '</w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '</w:numbering>'
    const li = (ilvl: number, text: string) =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
    const source = await buildDocx({
      bodyXml: li(0, 'picture') + li(1, 'unresolved') + li(2, 'spaced'),
      numberingXml,
      extraParts: [
        {
          path: 'word/_rels/numbering.xml.rels',
          xml:
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' +
            '</Relationships>',
          contentType: 'application/vnd.openxmlformats-package.relationships+xml',
        },
      ],
      withImage: true,
    })
    const parsed = await parseDocx(source)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const items = Array.from(editor.view.dom.querySelectorAll<HTMLElement>('.doc-li'))
    expect(items.map((el) => el.getAttribute('data-marker'))).toEqual(['', '\u2022', ''])
    expect(items[0].hasAttribute('data-marker-pic')).toBe(true)
    expect(items[0].style.getPropertyValue('--li-marker-pic')).toMatch(
      /^url\("data:image\/png;base64,/,
    )
    expect(items[1].hasAttribute('data-marker-pic')).toBe(false)
    // w:suff space on a picture level: the flags the margin-gap CSS rule keys on
    expect(items[2].hasAttribute('data-marker-pic')).toBe(true)
    expect(items[2].getAttribute('data-suff')).toBe('space')
    editor.destroy()
  })

  it('counts a numbered textbox anchor paragraph in the sequence and marks its stray line', async () => {
    const numberingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%1)"/>' +
      '<w:pPr><w:ind w:left="564" w:right="120" w:hanging="328"/></w:pPr></w:lvl>' +
      '</w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '</w:numbering>'
    const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    const li = (text: string) => `<w:p><w:pPr>${numPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
    const host =
      `<w:p><w:pPr>${numPr}<w:ind w:left="537" w:right="200" w:hanging="301"/></w:pPr>` +
      '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="s1" type="#_x0000_t202" ' +
      'style="position:absolute;margin-left:300pt;margin-top:1pt;width:77pt;height:15pt">' +
      '<v:textbox><w:txbxContent><w:p><w:r><w:t>$918,600</w:t></w:r></w:p></w:txbxContent></v:textbox>' +
      '</v:shape></w:pict></w:r><w:r><w:t>Total Amount Requested:</w:t></w:r></w:p>'
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: li('Duration') + host + li('Nature'), numberingXml }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const markers = Array.from(editor.view.dom.querySelectorAll('.doc-li')).map((el) =>
      el.getAttribute('data-marker'),
    )
    expect(markers).toEqual(['(a)', '(c)'])
    const wrapper = editor.view.dom.querySelector<HTMLElement>('[data-stray-marker]')
    expect(wrapper?.style.getPropertyValue('--li-marker')).toBe('"(b)"')
    const stray = wrapper?.querySelector<HTMLElement>('.doc-textbox-stray')
    expect(stray?.classList.contains('doc-li-stray')).toBe(true)
    expect(stray?.style.getPropertyValue('--li-left')).toBe('26.85pt')
    expect(stray?.style.getPropertyValue('--li-hang')).toBe('15.05pt')
    // the anchor paragraph's own w:ind right beats the level's end indent
    expect(stray?.style.getPropertyValue('margin-right')).toBe('10pt')
    expect(stray?.style.getPropertyValue('margin-inline-end')).toBe('')
    expect(wrapper?.style.getPropertyValue('margin-inline-end')).toBe('')
    editor.destroy()
  })

  it('the stray marker honors the wrapper flags a .doc-li marker honors (suff, clip, marker line height)', () => {
    const css = readFileSync(
      join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
      'utf8',
    )
    const marker = /\[data-stray-marker\] \.doc-li-stray::before \{([^}]*)\}/.exec(css)!
    expect(marker[1]).toContain('line-height: var(--li-marker-lh, inherit)')
    expect(marker[1]).toContain('color: var(--li-marker-color, inherit)')
    expect(css).toMatch(
      /\[data-stray-marker\]\[data-marker-clip\] \.doc-li-stray::before \{\s*visibility: hidden;/,
    )
    expect(css).toMatch(
      /\[data-stray-marker\]\[data-suff\] \.doc-li-stray::before \{\s*min-width: 0;/,
    )
    expect(css).toMatch(
      /\[data-stray-marker\]\[data-suff='space'\]:not\(\[data-marker-pic\]\) \.doc-li-stray::before \{\s*content: var\(--li-marker\) '\\00a0';/,
    )
  })

  it('picture bullets keep logical geometry and beat the space-suffix text rule', () => {
    const css = readFileSync(
      join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
      'utf8',
    )
    const picRules = [
      /\.doc-page \.doc-li\[data-marker-pic\]::before,\n[^{]*\{([^}]*)\}/,
      /\.doc-page \.doc-li\[data-marker-pic\]::before \{([^}]*)\}/,
      /\.doc-textbox-para\[data-marker-pic\]::before \{([^}]*)\}/,
    ].map((re) => re.exec(css)![1])
    // RTL lists mirror through margin-inline-end; no physical side anywhere
    expect(picRules[1]).toContain('margin-inline-end: max(')
    expect(picRules[2]).toContain('margin-inline-end: max(')
    for (const body of picRules) expect(body).not.toMatch(/\bleft\b|\bright\b/)
    // the nbsp content rules step aside for picture levels, whose gap is a margin
    expect(css).toMatch(/\[data-suff='space'\]\[data-marker\]:not\(\[data-marker-pic\]\)::before/)
    expect(css).toMatch(
      /\.doc-li\[data-suff='space'\]\[data-marker-pic\]::before,\n[^{]*\{\s*margin-inline-end: 0\.25em;/,
    )
  })

  it('decodes decimal and hexadecimal numeric references without changing source OOXML', async () => {
    const numberingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#61623;"/></w:lvl>' +
      '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0A7;"/></w:lvl>' +
      '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '</w:numbering>'
    const source = await buildDocx({
      bodyXml:
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>',
      numberingXml,
    })
    const parsed = await parseDocx(source)
    const parsedDef = parsed.numbering.get('1')!

    expect(parsedDef.levels[0].lvlText).toBe(String.fromCodePoint(61623))
    expect(parsedDef.levels[1].lvlText).toBe(String.fromCodePoint(0xf0a7))
    expect(
      computeListMarkers(
        [
          { numId: '1', ilvl: 0 },
          { numId: '1', ilvl: 1 },
        ],
        parsed.numbering,
      ),
    ).toEqual(['•', '▪'])

    const originals = parsed.blocks
      .filter((block) => !block.hidden && block.docxIndex !== null)
      .map((block) => ({ kind: 'original' as const, docxIndex: block.docxIndex! }))
    expect(await saveDocx(parsed, originals)).toEqual(source)
  })

  it('Chinese numbering and bracketed/circled lvlText', () => {
    const cn = def({
      numId: '8',
      levels: { 0: { numFmt: 'chineseCountingThousand', lvlText: '%1、', start: 1 } },
    })
    const markers = computeListMarkers(
      Array.from({ length: 11 }, () => ({ numId: '8', ilvl: 0 })),
      defs(cn),
    )
    expect(markers[0]).toBe('一、')
    expect(markers[9]).toBe('十、')
    expect(markers[10]).toBe('十一、')
  })

  it('symbol-font bullets decode by font; undecodable ones fall back to the default symbol', () => {
    const mk = (numId: string, lvlText: string, font?: string) =>
      def({
        numId,
        levels: { 0: { numFmt: 'bullet', lvlText, start: 1, ...(font ? { font } : {}) } },
      })
    const markers = computeListMarkers(
      [
        { numId: '1', ilvl: 0 }, // Wingdings 'l' = ●
        { numId: '2', ilvl: 0 }, // Wingdings PUA F0A7 = ▪
        { numId: '3', ilvl: 0 }, // Webdings decodes by its own table
        { numId: '4', ilvl: 0 }, // 0x7F is a hole in every Wingdings table → default
        { numId: '5', ilvl: 0 }, // PUA without a font → legacy font-agnostic mapping
      ],
      defs(
        mk('1', 'l', 'Wingdings'),
        mk('2', '', 'Wingdings'),
        mk('3', '', 'Webdings'),
        mk('4', '\uF07F', 'Wingdings'),
        mk('5', ''),
      ),
    )
    expect(markers).toEqual(['●', '▪', '🚍', '•', '•'])
  })

  it('bullet infos carry the original glyph (U+F0xx form) and the declared symbol font', () => {
    const mk = (numId: string, lvlText: string, font?: string) =>
      def({
        numId,
        levels: { 0: { numFmt: 'bullet', lvlText, start: 1, ...(font ? { font } : {}) } },
      })
    const infos = computeListMarkerInfos(
      [
        { numId: '1', ilvl: 0 },
        { numId: '2', ilvl: 0 },
        { numId: '3', ilvl: 0 },
        { numId: '4', ilvl: 0 },
        { numId: '5', ilvl: 0 },
      ],
      defs(
        mk('1', '\uF0B7', 'Symbol'),
        mk('2', 'l', 'Wingdings'), // raw byte normalized to U+F0xx
        mk('3', '\uF07F', 'Symbol'), // undecodable → default text, glyph still kept
        mk('4', '\uF0B7'), // no symbol font → plain substitute
        def({ numId: '5', levels: DECIMAL_3LVL.levels }),
      ),
    )
    expect(infos[0]).toEqual({ text: '•', symbolChar: '\uF0B7', symbolFont: 'Symbol' })
    expect(infos[1]).toEqual({ text: '●', symbolChar: '\uF06C', symbolFont: 'Wingdings' })
    expect(infos[2]).toEqual({ text: '•', symbolChar: '\uF07F', symbolFont: 'Symbol' })
    expect(infos[3]).toEqual({ text: '•' })
    expect(infos[4]).toEqual({ text: '1.', value: 1, number: '1' })
  })

  it('routes only solid round substitute glyphs through the size-adjusted aliases', () => {
    expect(substituteBullet('•')).toEqual({ glyph: '\u25cf', face: 'Symbol Bullet GO' })
    expect(substituteBullet('●')).toEqual({ glyph: '\u25cf', face: 'Wingdings Bullet GO' })
    expect(substituteBullet('▪')).toBeNull()
    expect(substituteBullet('1.')).toBeNull()
  })

  it('a symbol bullet on an atLeast item lifts the natural single line, without the inherited multiple', async () => {
    const numberingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/>' +
      '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/><w:sz w:val="20"/></w:rPr></w:lvl>' +
      '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '</w:numbering>'
    const face = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="22"/>'
    const source = await buildDocx({
      bodyXml:
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' +
        `<w:spacing w:line="27" w:lineRule="atLeast"/><w:rPr>${face}</w:rPr></w:pPr>` +
        `<w:r><w:rPr>${face}</w:rPr><w:t>item</w:t></w:r></w:p>`,
      numberingXml,
    })
    const parsed = await parseDocx(source)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const style = editor.view.dom.querySelector('.doc-li')!.getAttribute('style') ?? ''
    // Symbol 10pt ascent 10.05 + Courier New 11pt descent 3.30: Word paces these lines 13.4
    const lh = /--li-marker-lh: calc\(([\d.]+)pt/.exec(style)
    expect(Number(lh?.[1])).toBeCloseTo(13.36, 1)
    expect(style).toContain('(1 - 1) * var(--doc-line-factor,1.2) * 11pt')
    editor.destroy()
  })

  it('substitutes uncovered symbol bullets with the alias glyph at the declared size and follows the paragraph mark size', async () => {
    const numberingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/>' +
      '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr></w:lvl>' +
      '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '</w:numbering>'
    const source = await buildDocx({
      bodyXml:
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr>' +
        '<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>item</w:t></w:r></w:p>',
      numberingXml,
    })
    const parsed = await parseDocx(source)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const el = editor.view.dom.querySelector('.doc-li')!
    // no canvas in the test DOM → coverage probe fails → substitution path
    expect(el.getAttribute('data-marker')).toBe('\u25cf')
    const style = el.getAttribute('style') ?? ''
    expect(style).toContain("--li-marker-font: 'Symbol Bullet GO'")
    expect(style).not.toContain('--li-marker-scale')
    // Symbol's ascent tops the 12pt Calibri text: the bullet box carries Word's
    // max-ascent + max-descent line (1.0054 + 0.2686 em) and sits on the bottom;
    // a line multiple adds (m - 1) x the text face's single line, not m x the lift
    // (Word: Arial 12 + Symbol 12 at line=360 is 21.5pt, TNR 12 at line=480 28.5pt)
    expect(style).toContain(
      '--li-marker-lh: calc(15.288pt + (var(--doc-line-mult,1) - 1) * var(--doc-line-factor,1.2) * 12pt)',
    )
    expect(style).toContain('--li-marker-va: bottom')
    expect(style).toContain('--li-marker-size: 12pt')
    editor.destroy()
  })

  it("paints the number with the paragraph mark's own colour and highlight, the level colour first", async () => {
    const numberingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
      '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
      '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
      '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1)"/>' +
      '<w:rPr><w:color w:val="00B050"/></w:rPr></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>'
    const item = (numId: string, mark: string) =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>${mark}</w:pPr>` +
      '<w:r><w:t>item</w:t></w:r></w:p>'
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          item('1', '<w:rPr><w:color w:val="auto"/><w:highlight w:val="yellow"/></w:rPr>') +
          item('1', '<w:rPr><w:color w:val="C00000"/></w:rPr>') +
          item('1', '') +
          item('2', '<w:rPr><w:color w:val="C00000"/></w:rPr>'),
        numberingXml,
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const styles = Array.from(editor.view.dom.querySelectorAll('.doc-li')).map(
      (el) => el.getAttribute('style') ?? '',
    )
    expect(styles[0]).toContain('--li-marker-color: var(--docs-paper-ink)')
    expect(styles[0]).toContain('--li-marker-bg: #FFFF00')
    expect(styles[0]).toContain('--dk-li-mbg:')
    expect(styles[0]).not.toContain('--dk-li-mc')
    expect(styles[1]).toContain('--li-marker-color: #C00000')
    expect(styles[1]).toContain('--dk-li-mc:')
    expect(styles[1]).not.toContain('--li-marker-bg')
    expect(styles[2]).not.toContain('--li-marker-color')
    expect(styles[3]).toContain('--li-marker-color: #00B050')
    editor.destroy()
  })

  it('names Segoe UI Symbol for bullet glyphs the Word text face lacks', () => {
    expect(markerFallbackFace('▸', 'Calibri')).toBe('Segoe UI Symbol')
    expect(markerFallbackFace('▸', 'Times New Roman')).toBe('Segoe UI Symbol')
    expect(markerFallbackFace('➢', 'Roboto')).toBe('Segoe UI Symbol')
    expect(markerFallbackFace('■', 'Calibri')).toBe('Segoe UI Symbol')
    expect(markerFallbackFace('■', 'Arial')).toBeNull()
    expect(markerFallbackFace('●', 'Cambria')).toBe('Segoe UI Symbol')
    expect(markerFallbackFace('•', 'Calibri')).toBeNull()
    expect(markerFallbackFace('●', 'Calibri')).toBeNull()
    expect(markerFallbackFace('▸', 'Segoe UI Symbol')).toBeNull()
    expect(markerFallbackFace('', 'Symbol')).toBeNull()
    expect(markerFallbackFace('1.', 'Calibri')).toBeNull()
  })

  // Word probe: Calibri 11 paragraphs, lvlText U+25B8 with no level rFonts draw the
  // marker in Segoe UI Symbol and the first line grows 13.44 -> 14.88pt (its hhea
  // ascent 1.0791em over Calibri's 0.952); U+2022 stays in Calibri at 13.44
  it('lifts the first line by the Segoe UI Symbol fallback of a glyph the mark face lacks', async () => {
    const lvl = (id: string, glyph: string, rPr = '') =>
      `<w:abstractNum w:abstractNumId="${id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>` +
      `<w:lvlText w:val="${glyph}"/>${rPr}<w:pPr><w:ind w:left="460" w:hanging="260"/></w:pPr></w:lvl></w:abstractNum>`
    const numberingXml =
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      lvl('0', '▸') +
      lvl('1', '•') +
      lvl(
        '2',
        '▸',
        '<w:rPr><w:rFonts w:ascii="Segoe UI Symbol" w:hAnsi="Segoe UI Symbol"/></w:rPr>',
      ) +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
      '<w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num></w:numbering>'
    const item = (numId: string) =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>` +
      '<w:r><w:t>item</w:t></w:r></w:p>'
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: item('1') + item('2') + item('3'),
        numberingXml,
        stylesXml:
          '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
          '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>' +
          '<w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>',
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.storage.listNumbering.styles = parsed.styles
    editor.storage.listNumbering.docDefaults = parsed.docDefaults
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const items = [...editor.view.dom.querySelectorAll('.doc-li')]
    const [tri, dot, seg] = items.map((el) => el.getAttribute('style') ?? '')
    expect(items[0].getAttribute('data-marker')).toBe('▸')
    expect(tri).toContain("--li-marker-font: 'Segoe UI Symbol GO',")
    expect(tri).toContain('--li-marker-size: 11pt')
    expect(tri).toContain(
      '--li-marker-lh: calc(14.825pt + (var(--doc-line-mult,1) - 1) * var(--doc-line-factor,1.2) * 11pt)',
    )
    expect(tri).toContain('--li-marker-va: bottom')
    expect(dot).not.toContain('--li-marker-lh')
    expect(dot).not.toContain('Segoe')
    expect(seg).toContain('--li-marker-font: "Segoe UI Symbol"')
    expect(seg).not.toContain('--li-marker-lh: 0')
    expect(seg).toContain(
      '--li-marker-lh: calc(14.825pt + (var(--doc-line-mult,1) - 1) * var(--doc-line-factor,1.2) * 11pt)',
    )
    editor.destroy()
  })

  it('pins a substitute bullet box flat when the text face is taller than the Symbol line', async () => {
    const numberingXml =
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/>' +
      '<w:lvlText w:val="\uF0B7"/><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/><w:sz w:val="20"/></w:rPr>' +
      '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    const rPr =
      '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr>'
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${rPr}</w:pPr>` +
          `<w:r>${rPr}<w:t>item</w:t></w:r></w:p>`,
        numberingXml,
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const style = editor.view.dom.querySelector('.doc-li')!.getAttribute('style') ?? ''
    // Symbol 10pt ascent + Times descent (12.65pt) stays under the 13.8pt text line
    expect(style).toContain("--li-marker-font: 'Symbol Bullet GO'")
    expect(style).toContain('--li-marker-lh: 0')
    expect(style).not.toContain('--li-marker-va')
    editor.destroy()
  })

  // Calibri 12 text whose runs name only an East Asian face, Symbol 12 bullet:
  // Word pitches the items 15.1-15.4pt (Symbol ascent + Calibri descent)
  it('lifts a Symbol bullet line by the inherited Latin face when the run names only an East Asian one', async () => {
    const numberingXml =
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/>' +
      '<w:lvlText w:val="\uF0B7"/><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>' +
      '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    const rPr = '<w:rPr><w:rFonts w:eastAsia="Times New Roman"/><w:sz w:val="24"/></w:rPr>'
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${rPr}</w:pPr>` +
          `<w:r>${rPr}<w:t>item</w:t></w:r>` +
          '<w:r><w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/></w:rPr><w:t> more</w:t></w:r></w:p>',
        numberingXml,
        stylesXml:
          '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
          '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>' +
          '<w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>',
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.storage.listNumbering.styles = parsed.styles
    editor.storage.listNumbering.docDefaults = parsed.docDefaults
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const style = editor.view.dom.querySelector('.doc-li')!.getAttribute('style') ?? ''
    const linePt = Number(/--li-marker-lh: calc\(([\d.]+)pt/.exec(style)?.[1])
    expect(linePt).toBeGreaterThan(15.2)
    expect(linePt).toBeLessThan(15.4)
    editor.destroy()
  })

  // Word draws the bullet with the paragraph mark's run properties: a resume
  // whose 9pt items carry no mark rPr under an 11pt Normal shows an 11pt
  // bullet and a taller first line (15.93pt against 14.79pt text lines)
  it('sizes a text bullet from the paragraph mark, else the style, never the first run', async () => {
    const numberingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\u2022"/>' +
      '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>' +
      '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '</w:numbering>'
    const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    const run = '<w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>item</w:t></w:r>'
    const source = await buildDocx({
      bodyXml:
        `<w:p><w:pPr>${numPr}</w:pPr>${run}</w:p>` +
        `<w:p><w:pPr>${numPr}<w:rPr><w:sz w:val="28"/></w:rPr></w:pPr>${run}</w:p>` +
        `<w:p><w:pPr>${numPr}<w:rPr><w:sz w:val="18"/></w:rPr></w:pPr>${run}</w:p>`,
      numberingXml,
    })
    const parsed = await parseDocx(source)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const [noMark, bigMark, sameMark] = Array.from(
      editor.view.dom.querySelectorAll('.doc-li'),
      (el) => el.getAttribute('style') ?? '',
    )
    // no mark rPr: the style chain (docDefaults 10pt here), not the 9pt run
    expect(noMark).toContain('--li-marker-size: 10pt')
    expect(noMark).toContain('--li-marker-lh: calc(')
    expect(bigMark).toContain('--li-marker-size: 14pt')
    expect(bigMark).toContain('--li-marker-lh: calc(')
    expect(sameMark).toContain('--li-marker-size: 9pt')
    expect(sameMark).not.toContain('--li-marker-lh')
    editor.destroy()
  })

  it('keeps the bullet box flat on exact lines, direct or style-level', async () => {
    const numberingXml =
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/>' +
      '<w:lvlText w:val="\uF0B7"/><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>' +
      '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    const item = (pPr: string) =>
      `<w:p><w:pPr>${pPr}<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr>` +
      '<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>item</w:t></w:r></w:p>'
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          item('<w:spacing w:line="240" w:lineRule="exact"/>') +
          item('<w:pStyle w:val="Tight"/>') +
          item('<w:pStyle w:val="Tight"/><w:spacing w:line="276" w:lineRule="auto"/>') +
          item(''),
        numberingXml,
        extraStylesXml:
          '<w:style w:type="paragraph" w:styleId="Tight"><w:name w:val="Tight"/>' +
          '<w:pPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr></w:style>',
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.storage.listNumbering.styles = parsed.styles
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const styles = [...editor.view.dom.querySelectorAll('.doc-li')].map(
      (el) => el.getAttribute('style') ?? '',
    )
    expect(styles[0]).not.toContain('--li-marker-lh')
    expect(styles[0]).not.toContain('--li-marker-va')
    expect(styles[1]).not.toContain('--li-marker-lh')
    expect(styles[1]).not.toContain('--li-marker-va')
    // a direct auto rule overrides the style's exact one
    expect(styles[2]).toContain('--li-marker-va: bottom')
    expect(styles[3]).toContain('--li-marker-va: bottom')
    editor.destroy()
  })

  it('an East Asian marker face keeps its leading out of exact lines', async () => {
    const numberingXml =
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/>' +
      '<w:lvlText w:val="\u2022"/><w:rPr><w:rFonts w:ascii="Malgun Gothic" w:eastAsia="Malgun Gothic" w:hAnsi="Malgun Gothic"/></w:rPr>' +
      '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    const rPr =
      '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="22"/></w:rPr>'
    const item = (pPr: string) =>
      `<w:p><w:pPr>${pPr}<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${rPr}</w:pPr>` +
      `<w:r>${rPr}<w:t>item</w:t></w:r></w:p>`
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: item('<w:spacing w:line="320" w:lineRule="exact"/>') + item(''),
        numberingXml,
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const [exact, auto] = [...editor.view.dom.querySelectorAll('.doc-li')].map(
      (el) => el.getAttribute('style') ?? '',
    )
    expect(exact).toContain('--li-marker-lh: 0')
    expect(exact).not.toContain('--li-marker-va')
    expect(auto).toContain('--li-marker-lh: calc(16.546pt')
    expect(auto).toContain('--li-marker-va: bottom')
    editor.destroy()
  })
})

describe('list marker decorations', () => {
  const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
  const numberingXml = (lvl: string) =>
    XML_DECL +
    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">${lvl}</w:lvl></w:abstractNum>` +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
    '</w:numbering>'
  const li =
    '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
    '<w:r><w:t>item</w:t></w:r></w:p>'

  async function renderLi(
    lvlXml: string,
    styles?: Map<string, StyleInfo>,
  ): Promise<{ el: Element; destroy: () => void }> {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: li, numberingXml: numberingXml(lvlXml) }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    if (styles) editor.storage.listNumbering.styles = styles
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    return { el: editor.view.dom.querySelector('.doc-li')!, destroy: () => editor.destroy() }
  }

  // 8px per char: predictable widths for the tab-advance assertions;
  // measuredFonts records the ctx font of each measurement
  const measuredFonts: string[] = []
  const fakeCtx = {
    font: '',
    measureText(s: string) {
      measuredFonts.push(this.font)
      return { width: s.length * 8 }
    },
  }
  const measureStub = vi
    .spyOn(HTMLCanvasElement.prototype, 'getContext')
    .mockReturnValue(fakeCtx as never)
  afterAll(() => measureStub.mockRestore())

  it('flags markers hanging left of a table cell text area as clipped (Word clips there)', async () => {
    const lvl =
      '<w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/>' +
      '<w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>'
    const item = (ind: string, text: string) =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${ind}</w:pPr>` +
      `<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`
    const cell = (paras: string) =>
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>' +
      `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${paras}</w:tc></w:tr></w:tbl>`
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          item('<w:ind w:left="195"/>', 'body: marker in the margin stays visible') +
          cell(
            item('<w:ind w:left="195"/>', 'cell: marker box ends 3pt left of the text area') +
              item('<w:ind w:left="300"/>', 'cell: marker still reaches into the text area') +
              item('<w:ind w:left="720" w:hanging="360"/>', 'cell: marker inside') +
              item(
                '<w:ind w:left="-186" w:firstLine="366"/>',
                'cell: first line pushes the marker in',
              ) +
              item(
                '<w:bidi/><w:ind w:left="-186" w:firstLine="0"/>',
                'cell: RTL start indent past the text area clips too',
              ) +
              item(
                '<w:ind w:left="195" w:firstLine="0"/>',
                'cell: explicit zero cancels the level hanging',
              ),
          ),
        numberingXml: numberingXml(lvl),
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const items = Array.from(editor.view.dom.querySelectorAll('.doc-li'))
    expect(items.map((el) => el.getAttribute('data-marker'))).toEqual(Array(7).fill('\u25cf'))
    expect(items.map((el) => el.hasAttribute('data-marker-clip'))).toEqual([
      false,
      true,
      false,
      false,
      false,
      true,
      false,
    ])
    editor.destroy()
  })

  it('numFmt "none" emits an empty data-marker (suppresses the CSS counter fallback)', async () => {
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="none"/><w:suff w:val="nothing"/><w:lvlText w:val=""/>' +
        '<w:pPr><w:ind w:left="432" w:hanging="432"/></w:pPr>',
    )
    expect(el.getAttribute('data-marker')).toBe('')
    expect(el.getAttribute('data-suff')).toBe('nothing')
    destroy()
  })

  it('a level with only a left indent has no hanging area: its cell marker is not clipped', async () => {
    const lvl =
      '<w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/>' +
      '<w:pPr><w:ind w:left="195"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>'
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>' +
          '<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>' +
          '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
          '<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>marker at the first-line position</w:t></w:r></w:p>' +
          '</w:tc></w:tr></w:tbl>',
        numberingXml: numberingXml(lvl),
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const item = editor.view.dom.querySelector('.doc-li') as HTMLElement
    expect(item.getAttribute('style')).toContain('--li-hang: 0pt')
    expect(item.hasAttribute('data-marker-clip')).toBe(false)
    editor.destroy()
  })

  it('markers overflowing the hanging area advance to the next default tab stop', async () => {
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="NEW-%1-FORMAT"/>' +
        '<w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr>',
    )
    expect(el.getAttribute('data-marker')).toBe('NEW-1-FORMAT')
    // 12 chars * 8px = 96px = 1440 twips from marker start 0 -> stop 2160 twips
    expect(el.getAttribute('style')).toContain('--li-tab: 108pt')
    destroy()
  })

  it('doNotUseIndentAsNumberingTabStop: the marker tab runs to the next tab stop, never to the hanging indent', async () => {
    const render = async (
      lvlTabs: string,
      flags: { indentNotTabStop?: boolean; defaultTabTwips?: number },
      ind = '<w:ind w:left="300" w:hanging="360"/>',
    ) => {
      const parsed = await parseDocx(
        await buildDocx({
          bodyXml:
            '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' +
            `${ind}</w:pPr><w:r><w:t>list text</w:t></w:r></w:p>`,
          numberingXml: numberingXml(
            '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
              `<w:pPr>${lvlTabs}<w:ind w:left="720" w:hanging="360"/></w:pPr>`,
          ),
        }),
      )
      const editor = new Editor({
        element: document.createElement('div'),
        extensions: editorExtensions,
      })
      Object.assign(editor.storage.listNumbering, flags)
      editor.storage.listNumbering.defs = parsed.numbering
      editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
      const style = editor.view.dom.querySelector('.doc-li')!.getAttribute('style') ?? ''
      editor.destroy()
      return style
    }
    const levelTab = '<w:tabs><w:tab w:val="num" w:pos="1080"/></w:tabs>'
    // "1." = 2 chars * 8px = 240 twips from -60: fits the hanging area, so the indent is the stop
    expect(await render(levelTab, {})).not.toContain('--li-tab')
    // flag on: the level's own tab stop (1080) is the next stop past the marker end (180)
    expect(await render(levelTab, { indentNotTabStop: true })).toContain('--li-tab: 57pt')
    // no custom stop (Word probe 2026-11-03): the hanging indent still stops the
    // tab when it comes before the next default grid stop (300 < 420 / 720)...
    expect(await render('', { indentNotTabStop: true, defaultTabTwips: 420 })).not.toContain(
      '--li-tab',
    )
    expect(await render('', { indentNotTabStop: true })).not.toContain('--li-tab')
    // ...and the default grid wins when it comes first (marker 360-600, grid 720, indent 1440)
    const wide = '<w:ind w:left="1440" w:hanging="1080"/>'
    expect(await render('', { indentNotTabStop: true }, wide)).toContain('--li-tab: 18pt')
    expect(await render('', {}, wide)).not.toContain('--li-tab')
  })

  it('level positive firstLine shifts the marker right of the text indent', async () => {
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1"/>' +
        '<w:pPr><w:ind w:left="432" w:firstLine="135"/></w:pPr>',
    )
    expect(el.getAttribute('data-marker')).toBe('A')
    const style = el.getAttribute('style') ?? ''
    // marker at 432+135=567, width 120 twips -> stop 720: no hang, box 7.65pt
    expect(style).toContain('--li-hang: 0pt')
    expect(style).toContain('text-indent: 6.75pt')
    expect(style).toContain('--li-tab: 7.65pt')
    destroy()
  })

  it('a paragraph firstLine (0 included) cancels the level hanging: marker at the first-line position, tab to the next default stop', async () => {
    const lvl =
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
      '<w:pPr><w:ind w:left="1032" w:hanging="360"/></w:pPr>'
    const item = (pPr: string) =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${pPr}</w:pPr>` +
      '<w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r></w:p>'
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="780" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="780"/></w:tblGrid>' +
          '<w:tr><w:tc><w:tcPr><w:tcW w:w="780" w:type="dxa"/></w:tcPr>' +
          item(
            '<w:bidi/><w:ind w:left="-186" w:right="-390" w:firstLine="0"/><w:jc w:val="right"/>',
          ) +
          item(
            '<w:bidi/><w:ind w:left="-186" w:right="-390" w:firstLine="366"/><w:jc w:val="center"/>',
          ) +
          item('<w:ind w:left="720" w:firstLine="0"/>') +
          '</w:tc></w:tr></w:tbl>',
        numberingXml: numberingXml(lvl),
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const styles = Array.from(editor.view.dom.querySelectorAll('.doc-li')).map((el) => ({
      style: el.getAttribute('style') ?? '',
      clip: el.hasAttribute('data-marker-clip'),
    }))
    // RTL end-aligned "1." (16px = 240 twips) from -186 ends at 54 -> stop 720: box 906 twips,
    // no default hang; the negative start indent moves the box instead of a padding
    expect(styles[0].style).toContain('margin-inline-start: -9.3pt')
    expect(styles[0].style).toContain('--li-hang: 0pt')
    expect(styles[0].style).toContain('--li-tab: 45.3pt')
    expect(styles[0].style).not.toContain('--li-hang: 18pt')
    expect(styles[0].clip).toBe(false)
    // centered with firstLine 366: marker at 180, ends 420 -> stop 720
    expect(styles[1].style).toContain('text-indent: 18.3pt')
    expect(styles[1].style).toContain('--li-tab: 27pt')
    // LTR explicit zero: marker at 720, ends 960 -> stop 1440
    expect(styles[2].style).toContain('--li-hang: 0pt')
    expect(styles[2].style).toContain('--li-tab: 36pt')
    editor.destroy()
  })

  it('measures with the font the ::before inherits (Normal style chain, not Calibri 11pt)', async () => {
    const styles = new Map<string, StyleInfo>([
      [
        'Normal',
        {
          styleId: 'Normal',
          name: 'Normal',
          type: 'paragraph',
          isDefault: true,
          display: { font: 'Times New Roman', fontAscii: 'Times New Roman', sizeHalfPoints: 24 },
        },
      ],
    ])
    measuredFonts.length = 0
    const { destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="NEW-%1-FORMAT"/>' +
        '<w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr>',
      styles,
    )
    // 12pt Normal -> 16px, family from the default paragraph style
    expect(measuredFonts[0]).toBe('16px "Times New Roman", Calibri, sans-serif')
    destroy()
  })

  it('a level with left="0" firstLine="0" puts the marker at the margin and tabs to the next default stop', async () => {
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="Article %1."/>' +
        '<w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr>',
    )
    expect(el.getAttribute('data-marker')).toBe('Article I.')
    const style = el.getAttribute('style') ?? ''
    // 10 chars * 8px = 1200 twips from 0 -> stop 1440
    expect(style).toContain('--li-left: 0pt')
    expect(style).toContain('--li-hang: 0pt')
    expect(style).toContain('--li-tab: 72pt')
    destroy()
  })

  it('the marker tab lands on the paragraph custom tab stop, not the default grid', async () => {
    const lvl =
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
      '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
    const item = (pPr: string) =>
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${pPr}</w:pPr>` +
      '<w:r><w:t>item</w:t></w:r></w:p>'
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          item(
            '<w:tabs><w:tab w:val="left" w:pos="4320"/></w:tabs><w:ind w:left="360" w:firstLine="360"/>',
          ) +
          item(
            '<w:tabs><w:tab w:val="left" w:pos="1080"/></w:tabs><w:ind w:left="360" w:firstLine="0"/>',
          ) +
          item('<w:tabs><w:tab w:val="left" w:pos="4320"/></w:tabs>'),
        numberingXml: numberingXml(lvl),
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
    })
    editor.storage.listNumbering.defs = parsed.numbering
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
    const styles = Array.from(editor.view.dom.querySelectorAll('.doc-li')).map(
      (el) => el.getAttribute('style') ?? '',
    )
    // marker at 720 ends 960: the 4320 stop, not 1440
    expect(styles[0]).toContain('--li-tab: 180pt')
    // marker at 360 ends 600: the 1080 stop replaces the cleared 720 default
    expect(styles[1]).toContain('--li-tab: 36pt')
    // level hanging fits the marker: text at the hanging edge, no tab box
    expect(styles[2]).not.toContain('--li-tab')
    editor.destroy()
  })

  it('a level with only left="0" has no hanging area: marker at the margin, tab to the next stop', async () => {
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
        '<w:pPr><w:ind w:left="0"/></w:pPr>',
    )
    const style = el.getAttribute('style') ?? ''
    expect(style).toContain('--li-left: 0pt')
    expect(style).toContain('--li-hang: 0pt')
    // 2 chars * 8px = 240 twips -> stop 720
    expect(style).toContain('--li-tab: 36pt')
    destroy()
  })

  it('a level with only w:left keeps the Normal style firstLine: marker at the first-line position (Word)', async () => {
    const styles = new Map<string, StyleInfo>([
      [
        'Normal',
        {
          styleId: 'Normal',
          name: 'Normal',
          type: 'paragraph',
          isDefault: true,
          display: { indentRightTwips: 142, indentFirstLineTwips: 700 },
        },
      ],
    ])
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
        '<w:pPr><w:ind w:left="0"/></w:pPr>',
      styles,
    )
    const style = el.getAttribute('style') ?? ''
    expect(style).toContain('--li-left: 0pt')
    expect(style).toContain('--li-hang: 0pt')
    expect(style).toContain('text-indent: 35pt')
    // marker 700..940 twips -> tab to the 1440 stop
    expect(style).toContain('--li-tab: 37pt')
    destroy()
  })

  it('a style hanging survives a level w:ind that declares only w:left', async () => {
    const styles = new Map<string, StyleInfo>([
      [
        'Normal',
        {
          styleId: 'Normal',
          name: 'Normal',
          type: 'paragraph',
          isDefault: true,
          display: { indentLeftTwips: 0, indentFirstLineTwips: -400 },
        },
      ],
    ])
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
        '<w:pPr><w:ind w:left="720"/></w:pPr>',
      styles,
    )
    const style = el.getAttribute('style') ?? ''
    expect(style).toContain('--li-left: 36pt')
    expect(style).toContain('--li-hang: 20pt')
    expect(style).not.toContain('text-indent')
    destroy()
  })

  it('a level hanging beats the style firstLine; an oversized marker adds its extra ascent outside the line multiple', async () => {
    const styles = new Map<string, StyleInfo>([
      [
        'Normal',
        {
          styleId: 'Normal',
          name: 'Normal',
          type: 'paragraph',
          isDefault: true,
          display: {
            font: 'Times New Roman',
            fontAscii: 'Times New Roman',
            sizeHalfPoints: 24,
            indentFirstLineTwips: 700,
          },
        },
      ],
    ])
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
        '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr><w:sz w:val="28"/></w:rPr>',
      styles,
    )
    const style = el.getAttribute('style') ?? ''
    expect(style).toContain('--li-hang: 18pt')
    expect(style).not.toContain('text-indent')
    // TNR 14pt number over 12pt text: (14 - 12) x (1.15 - 0.2163) = 1.867pt (Word +1.8)
    expect(style).toContain(
      '--li-marker-lh: calc(var(--doc-line-factor,1.2) * 12pt * var(--doc-line-mult,1) + 1.867pt)',
    )
    destroy()
  })

  it('a right-aligned marker without a hanging area still tabs to the next stop', async () => {
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlJc w:val="right"/><w:lvlText w:val="%1."/>' +
        '<w:pPr><w:ind w:left="720" w:firstLine="0"/></w:pPr>',
    )
    const style = el.getAttribute('style') ?? ''
    // marker ends at 720 (box 480..720), text at the 1440 stop: box 960 twips
    expect(style).toContain('--li-hang: 12pt')
    expect(style).toContain('--li-tab: 48pt')
    destroy()
  })

  it('lvlJc right hangs the marker so its end sits at the marker position', async () => {
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlJc w:val="right"/><w:lvlText w:val="%1.%1.%1"/>' +
        '<w:pPr><w:ind w:left="2160" w:hanging="180"/></w:pPr>',
    )
    expect(el.getAttribute('data-marker')).toBe('1.1.1')
    const style = el.getAttribute('style') ?? ''
    // 5 chars * 8px = 600 twips: hang 180 + 600
    expect(style).toContain('--li-hang: 39pt')
    expect(style).not.toContain('--li-tab')
    destroy()
  })

  it('the level rPr color and a text-font bullet reach the marker as custom properties', async () => {
    const colored = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="ordinalText"/><w:lvlText w:val="%1."/>' +
        '<w:pPr><w:ind w:left="132" w:hanging="132"/></w:pPr><w:rPr><w:color w:val="FFC000"/><w:sz w:val="52"/></w:rPr>',
    )
    expect(colored.el.getAttribute('data-marker')).toBe('First.')
    const style = colored.el.getAttribute('style') ?? ''
    expect(style).toContain('--li-marker-color: #FFC000')
    expect(style).toContain('--dk-li-mc:')
    expect(style).toContain('--li-marker-size: 26pt')
    expect(style).toContain('--li-marker-lh: calc(')
    colored.destroy()

    const bullet = await renderLi(
      '<w:numFmt w:val="bullet"/><w:lvlText w:val="o"/>' +
        '<w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/></w:rPr>',
    )
    expect(bullet.el.getAttribute('data-marker')).toBe('o')
    expect(bullet.el.getAttribute('style')).toContain('--li-marker-font: "Courier New"')
    expect(bullet.el.getAttribute('style')).toContain('--li-marker-lh: 0')
    bullet.destroy()
  })

  it('the level rPr bold and italic reach the marker as custom properties', async () => {
    const { el, destroy } = await renderLi(
      '<w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%1)"/>' +
        '<w:pPr><w:ind w:left="1440" w:hanging="720"/></w:pPr><w:rPr><w:b/><w:bCs/><w:i/></w:rPr>',
    )
    expect(el.getAttribute('data-marker')).toBe('i)')
    const style = el.getAttribute('style') ?? ''
    expect(style).toContain('--li-marker-weight: bold')
    expect(style).toContain('--li-marker-style: italic')
    destroy()
  })

  describe('a numbering level without w:ind', () => {
    const DECIMAL = '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'
    const NO_SUFFIX = '<w:suff w:val="nothing"/>'
    const item = (pPr = '') =>
      `<w:p><w:pPr>${pPr}<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>` +
      '<w:r><w:t>item</w:t></w:r></w:p>'
    const styleOf = (id: string, display: StyleInfo['display'], isDefault = false): StyleInfo => ({
      styleId: id,
      name: id,
      type: 'paragraph',
      ...(isDefault ? { isDefault } : {}),
      display,
    })

    async function open(lvlXml: string, bodyXml: string, styles?: StyleInfo[]) {
      const source = await buildDocx({ bodyXml, numberingXml: numberingXml(lvlXml) })
      const parsed = await parseDocx(source)
      const editor = new Editor({
        element: document.createElement('div'),
        extensions: editorExtensions,
      })
      if (styles) editor.storage.listNumbering.styles = new Map(styles.map((x) => [x.styleId, x]))
      editor.storage.listNumbering.defs = parsed.numbering
      editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
      const items = () => Array.from(editor.view.dom.querySelectorAll<HTMLElement>('.doc-li'))
      return { editor, parsed, source, items, style: () => items()[0].getAttribute('style') ?? '' }
    }

    it('adds no indent: the number sits at the margin and its tab runs to the next default stop', async () => {
      const { editor, style } = await open(DECIMAL, item())
      expect(style()).toContain('--li-left: 0pt')
      expect(style()).toContain('--li-hang: 0pt')
      // "1." is 240 twips wide -> the 720 stop
      expect(style()).toContain('--li-tab: 36pt')
      expect(style()).not.toContain('text-indent')
      editor.destroy()
    })

    it('the tab lands on the level tab stop when it has one', async () => {
      const { editor, style } = await open(
        DECIMAL + '<w:pPr><w:tabs><w:tab w:val="left" w:pos="312"/></w:tabs></w:pPr>',
        item(),
      )
      expect(style()).toContain('--li-left: 0pt')
      expect(style()).toContain('--li-tab: 15.6pt')
      editor.destroy()
    })

    it("keeps the paragraph's first-line indent for the number, wrapped lines at the margin", async () => {
      for (const suff of ['nothing', 'space'] as const) {
        const { editor, items, style } = await open(
          DECIMAL + `<w:suff w:val="${suff}"/>`,
          item('<w:ind w:firstLine="480"/>'),
        )
        expect(items()[0].getAttribute('data-suff')).toBe(suff)
        expect(style()).toContain('--li-left: 0pt')
        expect(style()).toContain('--li-hang: 0pt')
        expect(style()).toContain('text-indent: 24pt')
        expect(style()).not.toContain('--li-tab')
        editor.destroy()
      }
    })

    it("the paragraph's own left and hanging indents apply as on any numbered paragraph", async () => {
      const { editor, style } = await open(DECIMAL, item('<w:ind w:left="720" w:hanging="360"/>'))
      expect(style()).toContain('--li-left: 36pt')
      expect(style()).toContain('--li-hang: 18pt')
      expect(style()).not.toContain('--li-left: 0pt')
      expect(style()).not.toContain('--li-tab')
      editor.destroy()
    })

    it("takes the paragraph style's indents: none on a heading, left and hanging where the style has them", async () => {
      const styles = [
        styleOf('Normal', {}, true),
        styleOf('Heading2', {}),
        styleOf('Hang', { indentLeftTwips: 420, indentFirstLineTwips: -420 }),
        styleOf('Out', { indentLeftTwips: -200 }),
      ]
      const { editor, items } = await open(
        DECIMAL + NO_SUFFIX,
        item('<w:pStyle w:val="Heading2"/>') +
          item('<w:pStyle w:val="Hang"/>') +
          item('<w:pStyle w:val="Out"/>'),
        styles,
      )
      const [heading, hang, out] = items().map((el) => el.getAttribute('style') ?? '')
      expect(heading).toContain('--li-left: 0pt')
      expect(heading).toContain('--li-hang: 0pt')
      expect(hang).toContain('--li-left: 21pt')
      expect(hang).toContain('--li-hang: 21pt')
      expect(out).toContain('margin-inline-start: -10pt')
      expect(out).toContain('--li-left: 0pt')
      editor.destroy()
    })

    it('in a table cell the number is not clipped and takes no indent either', async () => {
      const { editor, items, style } = await open(
        DECIMAL,
        '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>' +
          `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${item()}</w:tc></w:tr></w:tbl>`,
      )
      expect(style()).toContain('--li-left: 0pt')
      expect(style()).toContain('--li-hang: 0pt')
      expect(items()[0].hasAttribute('data-marker-clip')).toBe(false)
      editor.destroy()
    })

    it('Enter numbers the next paragraph, Backspace leaves a plain paragraph, and a save keeps w:numPr and w:ind', async () => {
      const { editor, parsed, source, items } = await open(
        DECIMAL + NO_SUFFIX,
        item('<w:ind w:firstLine="480"/>'),
      )
      const originals = parsed.blocks
        .filter((block) => !block.hidden && block.docxIndex !== null)
        .map((block) => ({ kind: 'original' as const, docxIndex: block.docxIndex! }))
      expect(await saveDocx(parsed, originals)).toEqual(source)

      editor.commands.setTextSelection(editor.state.doc.firstChild!.nodeSize - 1)
      const press = (key: string) =>
        editor.view.someProp('handleKeyDown', (f) =>
          f(editor.view, new KeyboardEvent('keydown', { key, bubbles: true })),
        )
      expect(press('Enter')).toBe(true)
      expect(items().map((el) => el.getAttribute('data-marker'))).toEqual(['1.', '2.'])
      expect(items()[0].textContent).toBe('item')
      editor.commands.insertContent('next')

      const plan = pmDocToSavePlan(editor.getJSON() as never, parsed.blocks)
      const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      const saved = reparsed.blocks.filter((b) => b.list)
      expect(saved.map((b) => b.list)).toEqual([
        { kind: 'ordered', numId: '1', ilvl: 0 },
        { kind: 'ordered', numId: '1', ilvl: 0 },
      ])
      expect(saved.map((b) => b.format?.indentFirstLine)).toEqual([480, 480])
      expect(saved.map((b) => b.format?.indentLeft ?? null)).toEqual([null, null])
      expect(reparsed.numbering.get('1')?.levels[0]).not.toHaveProperty('indentLeft')

      editor.commands.setTextSelection(editor.state.doc.firstChild!.nodeSize + 1)
      expect(press('Backspace')).toBe(true)
      const second = editor.state.doc.child(1)
      expect(second.type.name).toBe('docParagraph')
      expect(second.attrs.indentLeft).toBeNull()
      editor.destroy()
    })

    it("a numbered text box anchor takes the style's left indent like any item, and keeps it out of its boxes", async () => {
      const host =
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
        '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="s1" type="#_x0000_t202" ' +
        'style="position:absolute;margin-left:300pt;margin-top:1pt;width:77pt;height:15pt">' +
        '<v:textbox><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></v:textbox>' +
        '</v:shape></w:pict></w:r><w:r><w:t>host</w:t></w:r></w:p>'
      const { editor } = await open(DECIMAL, host + item(), [
        styleOf('Normal', { indentLeftTwips: 400 }, true),
      ])
      const wrapper = editor.view.dom.querySelector<HTMLElement>('[data-stray-marker]')!
      const li = editor.view.dom.querySelector<HTMLElement>('.doc-li')!
      // "1." (240 twips) from 400 -> the 720 stop, on the anchor line as on the item
      for (const el of [wrapper, li]) {
        expect(el.style.getPropertyValue('--li-left')).toBe('20pt')
        expect(el.style.getPropertyValue('--li-tab')).toBe('16pt')
      }
      expect(wrapper.querySelector('.doc-li-stray')?.parentElement).toBe(wrapper)
      expect(wrapper.querySelector('.doc-textbox')?.closest('.doc-li-stray')).toBeNull()

      const css = readFileSync(
        join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
        'utf8',
      )
      const reset = /\.doc-page \[data-stray-marker\] > :not\(\.doc-li-stray\) \{([^}]*)\}/.exec(
        css,
      )!
      expect(reset[1]).toContain('text-indent: 0;')
      for (const name of ['hang', 'tab', 'marker-font', 'marker-size', 'marker-lh', 'marker-va'])
        expect(reset[1]).toContain(`--li-${name}: initial;`)
      expect(reset[1]).toContain('--li-marker-color: initial;')
      editor.destroy()
    })

    it('a level with the usual 720/360 indents renders as before', async () => {
      const { editor, style } = await open(
        DECIMAL + '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>',
        item(),
      )
      expect(style()).toBe(
        'direction: ltr; --doc-line-factor: var(--doc-line-factor-latin,1.2); --li-left: 36pt; --li-marker-size: 10pt; --li-hang: 18pt;',
      )
      editor.destroy()
    })
  })
})
