import { describe, expect, it } from 'vitest'
import { HeuristicMetrics } from '@genoffice/pptx-render'
import { buildDeckPptx, expandDeckLayout, parseDeckSpec } from '../src/slides/deck-spec'
import { parseDeckStyle } from '../src/slides/deck-style'
import { expandPageLayout } from '../src/slides/layout-containers'
import { reviewBuiltPage } from '../src/slides/page-audit'
import { buildPagePptx, parsePageSpecObject } from '../src/slides/page-spec'

const fontMetrics = new HeuristicMetrics()
const LONG =
  'Freight margins fell for the third year running while fuel, wages and port fees all rose faster than the rates carriers could pass on to shippers'

const text = (value: string, sizePt = 16, extra: Record<string, unknown> = {}) => ({
  type: 'text',
  paragraphs: [{ runs: [{ text: value, sizePt, color: '#111111' }] }],
  ...extra,
})
const card = (children: unknown[], extra: Record<string, unknown> = {}) => ({
  type: 'column',
  fill: '#EEEEEE',
  radius: 16,
  padding: 24,
  gap: 10,
  children,
  ...extra,
})

interface Flat {
  type: string
  x: number
  y: number
  w: number
  h: number
  _from: string
  [key: string]: unknown
}

async function expand(elements: unknown[]): Promise<Flat[]> {
  const page = await expandPageLayout({ background: '#FFFFFF', elements }, { fontMetrics })
  return (page as { elements: Flat[] }).elements
}

describe('expandPageLayout', () => {
  it('returns a page without containers as given', async () => {
    const page = { elements: [{ type: 'text', x: 1, y: 2, w: 300, h: 40 }] }
    expect(await expandPageLayout(page, { fontMetrics })).toBe(page)
  })

  it('lays a row of cards out as equal columns as tall as the tallest', async () => {
    const flat = await expand([
      {
        type: 'row',
        x: 80,
        y: 200,
        w: 1120,
        gap: 20,
        children: [
          card([text('Fuel', 24), text(LONG)]),
          card([text('Wages', 24), text('Up 18%')]),
          card([text('Rates', 24), text('Down 22%')]),
        ],
      },
    ])
    const cards = flat.filter((el) => el.type === 'shape')
    expect(cards.map((c) => c._from)).toEqual(['0.0', '0.1', '0.2'])
    expect(cards.map((c) => c.x)).toEqual([80, 460, 840])
    expect(new Set(cards.map((c) => c.w))).toEqual(new Set([360]))
    expect(new Set(cards.map((c) => c.h)).size).toBe(1)
    expect(cards[0]).toMatchObject({ shape: 'rect', fill: '#EEEEEE', radius: 16, y: 200 })

    const [title, body] = flat.filter((el) => el._from.startsWith('0.0.'))
    expect(title).toMatchObject({ x: 104, y: 224, w: 312, _from: '0.0.0' })
    expect(body!.y).toBe(title!.y + title!.h + 10)
    // the long body wraps over several lines at 312px, and the card ends one padding below it
    expect(body!.h).toBeGreaterThan(title!.h * 2)
    expect(cards[0]!.y + cards[0]!.h).toBe(body!.y + body!.h + 24)
    // paint order: each card before its own texts
    expect(flat.map((el) => el._from)).toEqual([
      '0.0',
      '0.0.0',
      '0.0.1',
      '0.1',
      '0.1.0',
      '0.1.1',
      '0.2',
      '0.2.0',
      '0.2.1',
    ])
  })

  it('shares a row by fixed widths and flex, and stretches a child without a height', async () => {
    const flat = await expand([
      {
        type: 'row',
        x: 0,
        y: 100,
        w: 1000,
        h: 300,
        gap: 0,
        children: [
          { type: 'image', url: 'https://example.com/a.png', w: 400 },
          { type: 'column', flex: 2, children: [text('A')] },
          { type: 'column', children: [text('B')] },
        ],
      },
    ])
    expect(flat[0]).toMatchObject({ type: 'image', x: 0, y: 100, w: 400, h: 300 })
    expect(flat[0]).not.toHaveProperty('flex')
    expect(flat[1]).toMatchObject({ x: 400, w: 400 })
    expect(flat[2]).toMatchObject({ x: 800, w: 200 })
  })

  it('shrinks given widths that do not fit the row, so no child leaves it', async () => {
    const col = (w?: number) => ({ type: 'column', ...(w ? { w } : {}), children: [text('A')] })
    const row = (children: unknown[]) => ({
      type: 'row',
      x: 80,
      y: 100,
      w: 1120,
      gap: 20,
      children,
    })
    const two = await expand([row([col(640), col(640)])])
    expect(two.map((el) => [el.x, el.w])).toEqual([
      [80, 550],
      [650, 550],
    ])
    const mixed = await expand([row([col(800), col(800), col()])])
    expect(mixed.map((el) => el.w)).toEqual([360, 360, 360])
    expect(mixed[2]!.x + mixed[2]!.w).toBe(1200)
  })

  it('gives a column child without a height the room that is left, and centers content otherwise', async () => {
    const [title, chart] = await expand([
      {
        type: 'column',
        x: 100,
        y: 100,
        w: 600,
        h: 500,
        gap: 20,
        children: [text('Revenue by quarter', 20), { type: 'chart', chart: 'bar' }],
      },
    ])
    expect(chart).toMatchObject({ x: 100, w: 600, y: title!.y + title!.h + 20 })
    expect(chart!.y + chart!.h).toBe(600)

    const [only] = await expand([
      { type: 'column', x: 0, y: 0, w: 400, h: 400, valign: 'middle', children: [text('Middle')] },
    ])
    expect(only!.y).toBe(Math.round((400 - only!.h) / 2))
  })

  it("takes a child's own gap before it and spreads a column over its height", async () => {
    const [a, b, c] = await expand([
      {
        type: 'column',
        x: 0,
        y: 0,
        w: 600,
        gap: 30,
        children: [text('Title', 30), text('Subtitle', 16, { gapBefore: 6 }), text('Body')],
      },
    ])
    expect(b!.y).toBe(a!.y + a!.h + 6)
    expect(c!.y).toBe(b!.y + b!.h + 30)
    expect(b).not.toHaveProperty('gapBefore')

    const spread = await expand([
      {
        type: 'column',
        x: 0,
        y: 100,
        w: 600,
        h: 500,
        valign: 'spread',
        children: [text('Top'), text('Middle'), text('Bottom')],
      },
    ])
    expect(spread[0]!.y).toBe(100)
    expect(spread[2]!.y + spread[2]!.h).toBe(600)
    const gap = spread[1]!.y - (spread[0]!.y + spread[0]!.h)
    expect(spread[2]!.y - (spread[1]!.y + spread[1]!.h)).toBe(gap)
    expect(gap).toBeGreaterThan(100)
  })

  it('shrinks a one-line text marked to fit until its width holds it', async () => {
    const sizeOf = (el: Flat) =>
      (el.paragraphs as { runs: { sizePt: number }[] }[])[0]!.runs[0]!.sizePt
    const [wide, narrow, plain] = await expand([
      {
        type: 'row',
        x: 0,
        y: 0,
        w: 1200,
        gap: 0,
        children: [
          text('1,234,567 units', 60, { fit: 'shrink', w: 900 }),
          text('1,234,567 units', 60, { fit: 'shrink', w: 150 }),
          text('1,234,567 units', 60, { w: 150 }),
        ],
      },
    ])
    expect(sizeOf(wide!)).toBe(60)
    expect(sizeOf(narrow!)).toBeLessThan(60)
    expect(narrow!.h).toBeLessThan(plain!.h)
    expect(sizeOf(plain!)).toBe(60)
    expect(narrow).not.toHaveProperty('fit')

    const [tiny] = await expand([
      {
        type: 'row',
        x: 0,
        y: 0,
        w: 40,
        children: [text('1,234,567 units', 60, { fit: 'shrink' })],
      },
    ])
    expect(sizeOf(tiny!)).toBe(30)
  })

  it('shrinks a text placed by hand that asks to fit, where it stands', async () => {
    const [title, plain] = await expand([
      {
        ...text('Scaled dot-product attention, piece by piece', 40),
        fit: 'shrink',
        x: 60,
        y: 40,
        w: 420,
        h: 60,
      },
      { ...text('Unmarked text keeps its size', 40), x: 60, y: 200, w: 200, h: 60 },
    ])
    const size = (el: Flat) =>
      (el.paragraphs as { runs: { sizePt: number }[] }[])[0]!.runs[0]!.sizePt
    expect(size(title!)).toBeLessThan(40)
    expect(title).toMatchObject({ x: 60, y: 40, w: 420, h: 60, _from: '0' })
    expect(title).not.toHaveProperty('fit')
    expect(size(plain!)).toBe(40)
  })

  it('nests a row inside a column and leaves a container without a place to the parser', async () => {
    const flat = await expand([
      {
        type: 'column',
        x: 80,
        y: 80,
        w: 800,
        gap: 16,
        children: [
          text('Heading', 28),
          { type: 'row', gap: 16, children: [card([text('One')]), card([text('Two')])] },
        ],
      },
      { type: 'row', children: [text('No place')] },
    ])
    const cards = flat.filter((el) => el.type === 'shape')
    expect(cards.map((c) => [c._from, c.x, c.w])).toEqual([
      ['0.1.0', 80, 392],
      ['0.1.1', 488, 392],
    ])
    expect(cards[0]!.y).toBe(flat[0]!.y + flat[0]!.h + 16)
    expect(flat.at(-1)).toMatchObject({ type: 'row', _from: '1' })
    const parsed = parsePageSpecObject({ elements: flat })
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.warnings).toEqual(['element 1: missing/non-numeric x/y/w/h, dropped'])
    expect(parsed.names).toEqual(['0.0', '0.1.0', '0.1.0.0', '0.1.1', '0.1.1.0'])
  })

  it('lays out containers six deep and names what it drops past the limit', async () => {
    const nest = (levels: number): unknown =>
      levels === 0
        ? text('Innermost')
        : { type: levels % 2 ? 'row' : 'column', children: [nest(levels - 1)] }
    const top = (levels: number) => ({ ...(nest(levels) as object), x: 80, y: 80, w: 800 })

    const six = await expand([top(6)])
    expect(six).toHaveLength(1)
    expect(six[0]).toMatchObject({ type: 'text', _from: '0.0.0.0.0.0.0', x: 80, w: 800 })
    const fine = parsePageSpecObject({ elements: six })
    if (!fine.ok) throw new Error(fine.error)
    expect(fine.warnings).toEqual([])

    const parsed = parsePageSpecObject({
      elements: [...(await expand([top(9)])), text('Kept', 16, { x: 80, y: 400, w: 400, h: 40 })],
    })
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.warnings).toEqual([
      'element 0.0.0.0.0.0.0.0.0: containers nest at most 8 deep, dropped',
    ])
  })

  it('names a row that has no children', async () => {
    const flat = await expand([
      { type: 'column', x: 80, y: 80, w: 800, children: [text('Heading'), { type: 'row', h: 40 }] },
    ])
    const parsed = parsePageSpecObject({ elements: flat })
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.warnings).toEqual(['element 0.1: row without children, dropped'])
  })

  it('builds a page whose measured boxes need no growing and pass the review', async () => {
    const page = await expandPageLayout(
      {
        background: '#FFFFFF',
        elements: [
          {
            type: 'row',
            x: 80,
            y: 160,
            w: 1120,
            gap: 24,
            children: [
              card([text('Fuel', 24), text(LONG)]),
              card([text('Wages', 24), text(`Driver pay: ${LONG}`)]),
            ],
          },
        ],
      },
      { fontMetrics },
    )
    const parsed = parsePageSpecObject(page)
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.warnings).toEqual([])
    const built = await buildPagePptx(parsed.spec, { fetchImage: async () => null, fontMetrics })
    const review = await reviewBuiltPage(built.bytes, parsed.spec, {
      metrics: fontMetrics,
      names: parsed.names,
    })
    expect(review).toEqual({ issues: [], notes: [], measured: 0 })
  })
})

describe('expandDeckLayout shrink on placed text', () => {
  it('reaches a page whose only layout work is a text box that asks to fit', async () => {
    const page = {
      elements: [
        {
          ...text('Scaled dot-product attention, piece by piece', 40),
          fit: 'shrink',
          x: 60,
          y: 40,
          w: 420,
          h: 60,
        },
      ],
    }
    const parsed = parseDeckSpec(await expandDeckLayout(JSON.stringify(page), { fontMetrics }))
    if (!parsed.ok) throw new Error(parsed.error)
    const run = (
      parsed.spec.pages[0]!.elements[0] as { paragraphs: { runs: { sizePt: number }[] }[] }
    ).paragraphs[0]!.runs[0]!
    expect(run.sizePt).toBeLessThan(40)
  })
})

describe('expandDeckLayout with a deck style', () => {
  const STYLE = {
    colors: { background: '#0B1220', text: '#E8EEF7', surface: '#131C2E', accent1: '#00D1B2' },
    fonts: { body: 'Arial' },
    text: { title: { sizePt: 36, bold: true }, body: { sizePt: 16 } },
    boxes: { card: { fill: 'surface', radius: 12, padding: 24 } },
  }
  const pageOf = (elements: unknown[]) => ({ background: 'background', elements })
  const styled = [
    { type: 'text', style: 'title', text: 'Exports hit a record', x: 80, y: 60, w: 900, h: 60 },
    {
      type: 'column',
      style: 'card',
      x: 80,
      y: 200,
      w: 400,
      children: [{ type: 'text', style: 'body', text: 'Up 19.3% on the year' }],
    },
    { type: 'text', style: 'ghost', text: 'Footer', x: 80, y: 640, w: 400, h: 30 },
  ]

  it('resolves the names against the style the deck carries, before the containers', async () => {
    const out = await expandDeckLayout(JSON.stringify({ style: STYLE, pages: [pageOf(styled)] }), {
      fontMetrics,
    })
    const parsed = parseDeckSpec(out)
    if (!parsed.ok) throw new Error(parsed.error)
    const page = parsed.spec.pages[0]!
    expect(page.background).toBe('#0B1220')
    expect(page.elements.map((el) => el.type)).toEqual(['text', 'shape', 'text', 'text'])
    expect(page.elements[0]).toMatchObject({
      paragraphs: [{ runs: [{ text: 'Exports hit a record', sizePt: 36, bold: true }] }],
    })
    expect(page.elements[1]).toMatchObject({ fill: '#131C2E', x: 80, y: 200, w: 400 })
    expect(page.elements[2]).toMatchObject({ x: 104, y: 224, w: 352 })
    expect(parsed.issues).toEqual([
      { page: 0, warnings: ['element 2: unknown style "ghost", its text keeps the defaults'] },
    ])
  })

  it("takes the style it is handed for pages that carry none, and a page's own over it", async () => {
    const plain = JSON.stringify({ pages: [pageOf(styled.slice(0, 1))] })
    const style = parseDeckStyle(JSON.stringify(STYLE))
    if (!style.ok) throw new Error(style.error)
    const handed = parseDeckSpec(await expandDeckLayout(plain, { fontMetrics, style: style.style }))
    if (!handed.ok) throw new Error(handed.error)
    expect(handed.spec.pages[0]!.background).toBe('#0B1220')

    const own = JSON.stringify({
      style: { ...STYLE, colors: { ...STYLE.colors, background: '#FFFFFF' } },
      ...pageOf(styled.slice(0, 1)),
    })
    const single = parseDeckSpec(await expandDeckLayout(own, { fontMetrics, style: style.style }))
    if (!single.ok) throw new Error(single.error)
    expect(single.spec.pages[0]!.background).toBe('#FFFFFF')
  })
})

describe('expandDeckLayout', () => {
  it('expands every page of a deck and leaves a deck without containers untouched', async () => {
    const plain = JSON.stringify({
      pages: [{ elements: [{ ...text('Plain'), x: 0, y: 0, w: 300, h: 40 }] }],
    })
    expect(await expandDeckLayout(plain, { fontMetrics })).toBe(plain)

    const deck = JSON.stringify({
      size: [960, 720],
      pages: [
        {
          elements: [
            { type: 'column', x: 60, y: 60, w: 840, children: [text('One'), text('Two')] },
          ],
        },
        { elements: [{ ...text('Plain'), x: 0, y: 0, w: 300, h: 40 }] },
      ],
    })
    const parsed = parseDeckSpec(await expandDeckLayout(deck, { fontMetrics }))
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.issues).toEqual([])
    expect(parsed.spec.pages.map((p) => p.elements.length)).toEqual([2, 1])
    expect(parsed.spec.pages[0]!.elements[1]).toMatchObject({ x: 60, w: 840 })
    const built = await buildDeckPptx(parsed.spec, { fetchImage: async () => null, fontMetrics })
    expect(built.bytes.length).toBeGreaterThan(0)
  })
})
