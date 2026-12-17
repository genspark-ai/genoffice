import { describe, expect, it } from 'vitest'
import { expandDeckLayout, parseDeckStyle } from '@genoffice/pipelines/slides'
import { FontSettler } from '../src/formats/font-menu'

const MENU = [
  { family: 'Inter', script: 'latin' as const },
  { family: 'Noto Sans SC', script: 'sc' as const },
]

const styleObject = (fonts: Record<string, string>) => ({
  colors: { background: '#FFFFFF', text: '#111111' },
  fonts,
  text: { title: { font: 'body', sizePt: 40, color: 'text' } },
  boxes: {},
  language: 'plain',
})

function style(fonts: Record<string, string>) {
  const parsed = parseDeckStyle(JSON.stringify(styleObject(fonts)))
  if (!parsed.ok) throw new Error(parsed.error)
  return parsed.style
}

const run = (font: string) => ({
  type: 'text',
  x: 0,
  y: 0,
  w: 400,
  h: 60,
  paragraphs: [{ runs: [{ text: 'A', font }] }],
})

const fontsOf = (text: string): string[] =>
  [...text.matchAll(/"font":"([^"]*)"/g)].map((m) => m[1]!)

describe('FontSettler', () => {
  it('reads a weight in the name and another name for a family as that family', () => {
    const s = new FontSettler(MENU, () => false)
    const out = s.style(style({ title: 'Inter SemiBold', body: 'Source Han Sans' }))
    expect(out.fonts).toEqual({ title: 'Inter', body: 'Noto Sans SC' })
    expect(s.swaps).toEqual([
      { written: 'Inter SemiBold', used: 'Inter' },
      { written: 'Source Han Sans', used: 'Noto Sans SC' },
    ])
  })

  it('gives a family nobody has the first one of the script the deck is written in', () => {
    const s = new FontSettler(MENU, () => false)
    s.script = 'sc'
    const cjk = s.style(style({ body: 'Nowhere Sans', latin: 'Nowhere Sans' }))
    expect(cjk.fonts).toEqual({ body: 'Noto Sans SC', latin: 'Inter' })
    // one name that stands in two families is reported with both
    expect(s.swaps.map((w) => w.used)).toEqual(['Noto Sans SC', 'Inter'])
  })

  it('keeps an installed family the menu does not list, with or without a weight', () => {
    const s = new FontSettler(MENU, (f) => f === 'Brand Grotesk')
    expect(s.style(style({ title: 'Brand Grotesk', body: 'Inter' })).fonts.title).toBe(
      'Brand Grotesk',
    )
    expect(s.swaps).toEqual([])
    expect(s.family('Brand Grotesk Bold')).toBe('Brand Grotesk')
  })

  it('changes nothing when the machine reports no family', () => {
    const s = new FontSettler([], () => false)
    const deck = style({ body: 'Nowhere Sans' })
    expect(s.style(deck)).toBe(deck)
    expect(s.family('Nowhere Sans', 'Inter')).toBe('Nowhere Sans')
    expect(s.swaps).toEqual([])
  })

  it('settles the fonts of a page with the style it is resolved with', async () => {
    const s = new FontSettler(MENU, () => false)
    const deckStyle = style({ title: 'Inter Black', body: 'Noto Sans SC' })
    const page = { elements: [run('title'), run('Inter Bold'), run('Nowhere Sans')] }
    const out = await expandDeckLayout(JSON.stringify(page), { style: deckStyle, fonts: s })
    expect(fontsOf(out)).toEqual(['Inter', 'Inter', 'Noto Sans SC'])
    // without a style a family nobody has stays as written
    const bare = await expandDeckLayout(JSON.stringify(page), { fonts: new FontSettler(MENU) })
    expect(fontsOf(bare)).toEqual(['title', 'Inter', 'Nowhere Sans'])
  })

  it('settles a style the spec carries, page by page, in lenient JSON too', async () => {
    const s = new FontSettler(MENU, () => false)
    s.script = 'sc'
    const deck = {
      style: styleObject({ head: 'Inter Black', body: 'Nowhere' }),
      pages: [
        { title: 'QUOTED', elements: [run('head'), run('Nowhere Too')] },
        { style: styleObject({ body: 'Inter', head: 'Nowhere' }), elements: [run('head')] },
      ],
    }
    // an unescaped quote inside a string, as a model writes it
    const lenient = JSON.stringify(deck).replace('QUOTED', 'the "hero" page')
    const out = await expandDeckLayout(lenient, { fonts: s })
    const pages = (JSON.parse(out) as { pages: unknown[] }).pages.map((p) =>
      fontsOf(JSON.stringify((p as { elements: unknown }).elements)),
    )
    expect(pages).toEqual([['Inter', 'Noto Sans SC'], ['Noto Sans SC']])
  })
})
