import { afterEach, describe, expect, it, vi } from 'vitest'
import { parseDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { checkMissingFonts, collectDocFonts, collectDocTextFonts } from '../src/renderer/font-check'
import {
  prefetchFaces,
  setFontMetricsProvider,
  setResolverEmbeddedFaces,
} from '../src/renderer/font-resolve'

/** fake 2d context: known families get distinct widths, unknown ones inherit the generic fallback */
function stubCanvas(availableFamilies: string[]) {
  const known = new Map(availableFamilies.map((f, i) => [f, 100 + (i + 1) * 10]))
  let current = 50
  const fake = {
    set font(spec: string) {
      const family = /"([^"]+)"/.exec(spec)?.[1]
      current =
        family !== undefined && known.has(family)
          ? known.get(family)!
          : spec.includes('monospace')
            ? 50
            : 60
    },
    measureText: () => ({ width: current }),
  }
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(
    fake as unknown as CanvasRenderingContext2D,
  )
}

/** fake installed-font index: these families are on the machine, every other one is not */
async function stubInstalledFonts(families: string[], asked: string[]) {
  const installed = new Set(families.map((f) => f.toLowerCase()))
  setFontMetricsProvider(async (family) =>
    installed.has(family)
      ? {
          unitsPerEm: 2048,
          hheaAscender: 1825,
          hheaDescender: -443,
          hheaLineGap: 87,
          typoAscender: null,
          typoDescender: null,
          typoLineGap: null,
          winAscent: 1825,
          winDescent: 443,
          xAvgCharWidth: 1000,
          codePageRange1: 0,
          useTypoMetrics: false,
        }
      : null,
  )
  await prefetchFaces(asked)
}

afterEach(() => {
  vi.restoreAllMocks()
  setFontMetricsProvider(undefined)
  setResolverEmbeddedFaces([])
})

describe('collectDocFonts', () => {
  it('gathers distinct run fonts from the parsed model', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="仿宋_GB2312"/></w:rPr><w:t>正文</w:t></w:r>' +
          '<w:r><w:rPr><w:rFonts w:eastAsia="楷体_GB2312"/></w:rPr><w:t>（承办）</w:t></w:r></w:p>' +
          '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="仿宋_GB2312"/></w:rPr><w:t>再来一段</w:t></w:r></w:p>',
      }),
    )
    const fonts = collectDocFonts(doc)
    expect(fonts).toContain('仿宋_GB2312')
    expect(fonts).toContain('楷体_GB2312')
    expect(fonts.filter((f) => f === '仿宋_GB2312')).toHaveLength(1)
  })
})

describe('checkMissingFonts', () => {
  it('reports a missing font with its first available substitute', () => {
    stubCanvas(['STSong', 'STKaiti'])
    // fresh module per stub: the 2d context is cached module-wide; a Han name
    // without a fontTable entry is SimSun class for Word
    expect(checkMissingFonts(['\u4eff\u5b8b_GB2312'])).toEqual([
      { name: '\u4eff\u5b8b_GB2312', substitute: 'STSong' },
    ])
  })

  it('reports null substitute when only the bundled fallback is left', () => {
    stubCanvas([])
    expect(checkMissingFonts(['楷体_GB2312'])).toEqual([{ name: '楷体_GB2312', substitute: null }])
  })

  it('says nothing when the declared font resolves', () => {
    stubCanvas(['黑体'])
    expect(checkMissingFonts(['黑体'])).toEqual([])
  })

  it('declared bundled subset faces still count as missing', () => {
    // 'GenOffice Songti SC' (internal alias) resolves but is never reported
    stubCanvas(['Noto Sans CJK SC', 'GenOffice Songti SC', 'STSong'])
    expect(checkMissingFonts(['Noto Sans CJK SC'])).toEqual([
      { name: 'Noto Sans CJK SC', substitute: 'STSong' },
    ])
  })

  it('says nothing about a font that is installed under the name of a bundled one', async () => {
    const names = ['Liberation Serif', 'liberation sans', 'Caladea', 'Noto Sans CJK SC']
    stubCanvas(names)
    await stubInstalledFonts(names, names)
    expect(checkMissingFonts(names)).toEqual([])
  })

  it('still reports a bundled name the installed-font index does not know', async () => {
    const names = ['Liberation Serif', 'Liberation Mono']
    stubCanvas([...names, 'Times New Roman'])
    await stubInstalledFonts(['Liberation Mono'], names)
    expect(checkMissingFonts(names)).toEqual([
      { name: 'Liberation Serif', substitute: 'Times New Roman' },
    ])
  })

  it('says nothing about a bundled name the document embeds', async () => {
    const names = ['Liberation Serif']
    stubCanvas(names)
    await stubInstalledFonts([], names)
    setResolverEmbeddedFaces([
      {
        family: 'Liberation Serif',
        ascent: 0.891,
        descent: 0.216,
        lineGap: 0.042,
        eastAsian: false,
      },
    ])
    expect(checkMissingFonts(names)).toEqual([])
  })

  it('says nothing about an embedded subset face the canvas probe cannot tell from the fallback', () => {
    const names = ['ABCDEF+Fixture Sans', 'ABCDEF+Fixture Serif']
    stubCanvas([])
    setResolverEmbeddedFaces([
      { family: names[0], ascent: 0.9, descent: 0.2, lineGap: 0, eastAsian: false },
    ])
    expect(checkMissingFonts(names).map((m) => m.name)).toEqual([names[1]])
  })

  it('treats every name in a semicolon-joined font as an alias', () => {
    stubCanvas(['SimSun'])
    expect(checkMissingFonts(['\u5b8b\u4f53;SimSun'])).toEqual([])
  })

  it('reports a semicolon-joined font once when none of its names resolve', () => {
    stubCanvas([])
    const missing = checkMissingFonts(['\u5b8b\u4f53;SimSun'])
    expect(missing).toHaveLength(1)
    expect(missing[0]?.name).toBe('\u5b8b\u4f53;SimSun')
  })
})

describe('collectDocFonts', () => {
  it('reports table cell runs, nested tables and the styles Latin slot', () => {
    const cell = (font: string, nested?: object) => ({
      paras: [''],
      richParas: [{ runs: [{ text: 'x', fontAscii: font }] }],
      ...(nested ? { nestedTables: [nested] } : {}),
    })
    const parsed = {
      blocks: [
        { type: 'table', table: { rows: [[cell('Cambria', { rows: [[cell('Georgia')]] })]] } },
      ],
      styles: new Map([['T', { display: { font: 'Noto Sans CJK SC', fontAscii: 'Calibri' } }]]),
    } as never
    expect(collectDocFonts(parsed).sort()).toEqual([
      'Calibri',
      'Cambria',
      'Georgia',
      'Noto Sans CJK SC',
    ])
  })
})

describe('collectDocTextFonts: only faces that draw text', () => {
  const codeStyle =
    '<w:style w:type="character" w:styleId="VerbatimChar"><w:name w:val="Verbatim Char"/>' +
    '<w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/>' +
    '<w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr></w:style>'

  it('a style no paragraph or run uses is declared but draws nothing', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: '<w:p><w:r><w:t>plain body</w:t></w:r></w:p>',
        extraStylesXml: codeStyle,
      }),
    )
    expect(collectDocFonts(parsed)).toContain('Consolas')
    expect(collectDocTextFonts(parsed)).not.toContain('Consolas')
    expect(collectDocTextFonts(parsed)).not.toContain('Georgia')
  })

  it('a used paragraph or character style and a run font are reported', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:pPr><w:pStyle w:val="Quote"/></w:pPr><w:r><w:t>quoted</w:t></w:r></w:p>' +
          '<w:p><w:r><w:rPr><w:rStyle w:val="VerbatimChar"/></w:rPr><w:t>code</w:t></w:r>' +
          '<w:r><w:rPr><w:rFonts w:ascii="Corbel" w:hAnsi="Corbel"/></w:rPr><w:t>label</w:t></w:r></w:p>',
        extraStylesXml: codeStyle,
      }),
    )
    const fonts = collectDocTextFonts(parsed)
    expect(fonts).toContain('Georgia')
    expect(fonts).toContain('Consolas')
    expect(fonts).toContain('Corbel')
  })

  it('an East Asian slot counts only when the document has East Asian text', async () => {
    const ea =
      '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="\uff2d\uff33 \u30b4\u30b7\u30c3\u30af"/></w:rPr>'
    const latinOnly = await parseDocx(
      await buildDocx({ bodyXml: `<w:p><w:r>${ea}<w:t>Introduction</w:t></w:r></w:p>` }),
    )
    expect(collectDocTextFonts(latinOnly)).toContain('Times New Roman')
    expect(collectDocTextFonts(latinOnly)).not.toContain('\uff2d\uff33 \u30b4\u30b7\u30c3\u30af')
    const japanese = await parseDocx(
      await buildDocx({
        bodyXml: `<w:p><w:r>${ea}<w:t>\u65e5\u672c\u8a9e\u306e\u672c\u6587</w:t></w:r></w:p>`,
      }),
    )
    expect(collectDocTextFonts(japanese)).toContain('\uff2d\uff33 \u30b4\u30b7\u30c3\u30af')
  })
})
