import { describe, expect, it } from 'vitest'
import { fontMenuBlock } from '@genoffice/pipelines/slides/prompts'
import {
  buildFontMenu,
  withNamedFamilies,
  normalizeStyleFonts,
  prepareStyleFonts,
  resolveFamily,
  rewriteSpecFonts,
  scriptOfText,
  type CatalogFont,
} from '../src/renderer/ai/style-fonts'

const SIYUAN_HEITI = String.fromCharCode(0x601d, 0x6e90, 0x9ed1, 0x4f53)
const CJK_TOPIC = String.fromCharCode(0x65b0, 0x80fd, 0x6e90)

const catalog = (installed: string[] = []): CatalogFont[] =>
  (
    [
      ['Montserrat', 'latin'],
      ['Inter', 'latin'],
      ['Playfair Display', 'latin'],
      ['Noto Sans SC', 'sc'],
      ['Noto Serif JP', 'ja'],
    ] as const
  ).map(([family, script]) => ({ family, script, installed: installed.includes(family) }))

const style = (cjk: string, latin: string, body: string) =>
  `Fonts\n  CJK title font: ${cjk}\n  Latin title font: ${latin}\n  Body font: ${body}\n  Title size: 32-48pt`

describe('font menu', () => {
  it('lists catalog families first and adds the picker families the machine has', () => {
    const menu = buildFontMenu(catalog(['Inter']), ['Arial', 'Georgia', 'Zapfino', 'PingFang SC'])
    expect(menu.slice(0, 5).map((o) => o.family)).toEqual(catalog().map((c) => c.family))
    expect(menu.find((o) => o.family === 'Inter')).toMatchObject({ installed: true, catalog: true })
    expect(menu.find((o) => o.family === 'Georgia')).toMatchObject({
      script: 'latin',
      installed: true,
      catalog: false,
    })
    expect(menu.find((o) => o.family === 'PingFang SC')?.script).toBe('sc')
    expect(menu.some((o) => o.family === 'Zapfino' || o.family === 'Calibri')).toBe(false)
  })

  it('keeps to the catalog when the machine cannot list its fonts, and says nothing when empty', () => {
    expect(buildFontMenu(catalog(), [])).toHaveLength(5)
    expect(fontMenuBlock([])).toBe('')
    const block = fontMenuBlock(buildFontMenu(catalog(), []))
    expect(block).toContain('\n  Latin: Montserrat, Inter, Playfair Display')
    expect(block).toContain('\n  Simplified CJK: Noto Sans SC')
    expect(block).not.toContain('Korean')
  })
})

describe('withNamedFamilies', () => {
  const menu = buildFontMenu(catalog(), ['Arial', 'Georgia', 'Lato', 'Zapfino', 'Skia'])
  const families = (said: string) =>
    withNamedFamilies(menu, ['Arial', 'Lato', 'Zapfino', 'Skia', '.Hidden UI'], said).map(
      (o) => o.family,
    )

  it('adds a family the request names when this machine has it', () => {
    expect(menu.map((o) => o.family)).not.toContain('Lato')
    const added = withNamedFamilies(menu, ['Lato'], 'Use Lato throughout, 18 pt body.')
    expect(added.at(-1)).toEqual({
      family: 'Lato',
      script: 'latin',
      installed: true,
      catalog: false,
    })
    expect(families('"title":"Zapfino"')).toContain('Zapfino')
  })

  it('finds a family written against CJK text, and a two-character CJK family', () => {
    const use = '\u7528'
    const face = '\u5b57\u4f53'
    const lishu = '\u96b6\u4e66'
    expect(families(`${use}Zapfino${face}`)).toContain('Zapfino')
    expect(families(`${use}Skiathos${face}`)).not.toContain('Skia')
    const added = withNamedFamilies(menu, [lishu, 'PT'], `${use}${lishu}, PT ${face}`)
    expect(added.map((o) => o.family).slice(menu.length)).toEqual([lishu])
    expect(added.at(-1)?.script).toBe('sc')
    const kana = '\u306e'
    expect(withNamedFamilies(menu, [lishu], `${lishu}${kana}`).at(-1)?.script).toBe('ja')
    expect(withNamedFamilies(menu, [lishu], `${use}${lishu}`, 'ja').at(-1)?.script).toBe('ja')
    expect(withNamedFamilies(menu, [lishu], `Set it in ${lishu}`, 'zh-TW').at(-1)?.script).toBe(
      'tc',
    )
  })

  it('leaves the menu as it is for a family not named, named inside a word, or not on this machine', () => {
    expect(families('A deck about skiing in Skiathos')).toEqual(menu.map((o) => o.family))
    expect(families('Set it in Futura')).toEqual(menu.map((o) => o.family))
    expect(families('Arial for the body')).toEqual(menu.map((o) => o.family))
  })
})

describe('resolveFamily', () => {
  const menu = buildFontMenu(catalog(), [])
  it('takes a name as listed, without its weight, or by what it is an alias of', () => {
    expect(resolveFamily('montserrat', menu)).toBe('Montserrat')
    expect(resolveFamily('Montserrat ExtraBold', menu)).toBe('Montserrat')
    expect(resolveFamily('Playfair Display Black Italic', menu)).toBe('Playfair Display')
    expect(resolveFamily(`${SIYUAN_HEITI} Heavy`, menu)).toBe('Noto Sans SC')
    expect(resolveFamily('Source Han Sans SC Bold', menu)).toBe('Noto Sans SC')
    expect(resolveFamily('Helvetica Neue', menu)).toBeUndefined()
  })
})

describe('normalizeStyleFonts', () => {
  const menu = buildFontMenu(catalog(), [])
  it('maps every font line onto the menu and names the families used', () => {
    const r = normalizeStyleFonts(
      style(`${SIYUAN_HEITI} Heavy`, 'Montserrat', `${SIYUAN_HEITI} Regular`),
      menu,
      scriptOfText(CJK_TOPIC),
    )
    expect(r.style).toBe(style('Noto Sans SC', 'Montserrat', 'Noto Sans SC'))
    expect(r.families).toEqual(['Noto Sans SC', 'Montserrat'])
    expect(r.body).toBe('Noto Sans SC')
  })

  it('gives an unknown name the first family of its script and leaves a Latin deck its CJK line', () => {
    const r = normalizeStyleFonts(
      style('none', 'Futura', 'Avenir Next'),
      menu,
      scriptOfText('Kyoto in four days'),
    )
    expect(r.style).toBe(style('none', 'Montserrat', 'Montserrat'))
    expect(r.families).toEqual(['Montserrat'])
    const jp = normalizeStyleFonts(style('Hiragino Mincho', 'Inter', 'Inter'), menu, 'ja')
    expect(jp.style).toBe(style('Noto Serif JP', 'Inter', 'Inter'))
  })

  it('changes nothing without a menu', () => {
    const text = style('A', 'B', 'C')
    expect(normalizeStyleFonts(text, [], 'latin')).toEqual({ style: text, families: [] })
  })
})

describe('scriptOfText', () => {
  const HAN_ONLY = String.fromCharCode(0x65b0, 0x80fd, 0x6e90)
  it('reads kana, hangul and Traditional forms off the text, and asks the app language for bare Han', () => {
    expect(scriptOfText('Kyoto in four days')).toBe('latin')
    expect(scriptOfText(HAN_ONLY + String.fromCharCode(0x306e))).toBe('ja')
    expect(scriptOfText(String.fromCharCode(0xd55c, 0xad6d))).toBe('ko')
    expect(scriptOfText(HAN_ONLY + String.fromCharCode(0x7522, 0x696d))).toBe('tc')
    expect(scriptOfText(HAN_ONLY)).toBe('sc')
    expect(scriptOfText(HAN_ONLY, 'ja')).toBe('ja')
    expect(scriptOfText(HAN_ONLY, 'zh-TW')).toBe('tc')
    expect(scriptOfText(HAN_ONLY, 'en')).toBe('sc')
    // forms Japanese shares with Traditional say nothing; a Japanese app keeps kanji Japanese
    const SHARED = String.fromCharCode(0x96fb, 0x6a5f, 0x5831, 0x696d)
    expect(scriptOfText(SHARED)).toBe('sc')
    expect(scriptOfText(SHARED + String.fromCharCode(0x7522), 'ja')).toBe('ja')
  })
})

describe('a style written as data', () => {
  const menu = buildFontMenu(catalog(['Inter']), [])
  const data = (fonts: Record<string, string>, quote?: string) =>
    JSON.stringify({
      colors: { background: '#FFFFFF', text: '#111111' },
      fonts,
      text: { title: { sizePt: 36, font: 'title' }, ...(quote ? { quote: { font: quote } } : {}) },
    })

  it('maps its font table and the families its text styles name, and stays a style object', () => {
    const r = normalizeStyleFonts(
      data(
        { title: `${SIYUAN_HEITI} Heavy`, latin: 'Montserrat Black', body: 'Futura' },
        'Playfair',
      ),
      menu,
      scriptOfText(CJK_TOPIC),
    )
    const style = JSON.parse(r.style)
    expect(style.fonts).toEqual({
      title: 'Noto Sans SC',
      latin: 'Montserrat',
      body: 'Noto Sans SC',
    })
    expect(style.text.title.font).toBe('title')
    expect(style.text.quote.font).toBe('Noto Sans SC')
    expect(r.families).toEqual(['Noto Sans SC', 'Montserrat'])
    expect(r.body).toBe('Noto Sans SC')
    expect(r.slots).toEqual(['title', 'latin', 'body'])
  })

  it('stands a Latin family in for a latin slot it cannot resolve, also in a CJK deck', () => {
    const r = normalizeStyleFonts(
      data({ title: 'Noto Sans SC', latin: 'Helvetica Neue', body: 'Noto Sans SC' }),
      menu,
      scriptOfText(CJK_TOPIC),
    )
    expect(JSON.parse(r.style).fonts.latin).toBe('Montserrat')
  })

  it('leaves a font table name on a page for the style to resolve', () => {
    const spec = '{"runs":[{"text":"128.4","font":"latin"},{"text":"x","font":"Futura"}]}'
    expect(rewriteSpecFonts(spec, menu, 'Noto Sans SC', ['title', 'latin', 'body'])).toBe(
      '{"runs":[{"text":"128.4","font":"latin"},{"text":"x","font":"Noto Sans SC"}]}',
    )
  })

  it('swaps a family it could not fetch, in the object', async () => {
    const r = await prepareStyleFonts(
      data({ title: 'Playfair Display', body: 'Inter' }),
      menu,
      'latin',
      async () => false,
    )
    expect(JSON.parse(r.style).fonts).toEqual({ title: 'Inter', body: 'Inter' })
  })
})

describe('prepareStyleFonts', () => {
  it('downloads the catalog families the style names, once each', async () => {
    const menu = buildFontMenu(catalog(['Inter']), [])
    const asked: string[] = []
    const r = await prepareStyleFonts(
      style('none', 'Playfair Display', 'Inter'),
      menu,
      'latin',
      async (f) => {
        asked.push(f)
        return true
      },
    )
    expect(asked).toEqual(['Playfair Display'])
    expect(r.families).toEqual(['Playfair Display', 'Inter'])
    expect(menu.find((o) => o.family === 'Playfair Display')?.installed).toBe(true)
  })

  it('swaps a family that cannot be fetched for an installed one of its script', async () => {
    const menu = buildFontMenu(catalog(['Inter']), [])
    const r = await prepareStyleFonts(
      style('none', 'Playfair Display', 'Inter'),
      menu,
      'latin',
      async () => {
        throw new Error('offline')
      },
    )
    expect(r.style).toBe(style('none', 'Inter', 'Inter'))
    expect(r.families).toEqual(['Inter'])
  })
})

describe('rewriteSpecFonts', () => {
  const menu = buildFontMenu(catalog(), [])
  it('maps the fonts a page names onto the menu and gives unknown ones the body font', () => {
    const spec =
      '{"elements":[{"type":"text","paragraphs":[{"runs":[' +
      '{"text":"A","font":"Montserrat Black"},{"text":"B","font" : "\\u601d\\u6e90\\u9ed1\\u4f53"},{"text":"C","font":"Futura"}]}]}]}'
    const out = JSON.parse(rewriteSpecFonts(spec, menu, 'Inter'))
    expect(out.elements[0].paragraphs[0].runs.map((r: { font: string }) => r.font)).toEqual([
      'Montserrat',
      'Noto Sans SC',
      'Inter',
    ])
    expect(rewriteSpecFonts(spec, menu)).toContain('"font":"Futura"')
    expect(rewriteSpecFonts(spec, [], 'Inter')).toBe(spec)
  })
})
