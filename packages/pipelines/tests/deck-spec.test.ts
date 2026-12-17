import { describe, expect, it } from 'vitest'
import { getSlideNotes, getSlideTransition, openPptx } from '@genoffice/pptx-engine'
import { buildDeckPptx, MAX_DECK_SPEC_RAW_CHARS, parseDeckSpec } from '../src/slides/deck-spec'
import { parsePageSpec } from '../src/slides/page-spec'
import type { OutlinePage } from '../src/slides/outline'
import {
  checkPageAgainstOutline,
  offPaletteColors,
  pageColors,
  stylePalette,
} from '../src/slides/stage-check'

const textEl = (text: string, over: Record<string, unknown> = {}) => ({
  type: 'text',
  x: 80,
  y: 60,
  w: 800,
  h: 90,
  paragraphs: [{ runs: [{ text, sizePt: 24, color: '#F5F5F5' }] }],
  ...over,
})

const validPage = (text = 'Quarterly wins across regions') => ({
  background: '#0E1A2B',
  elements: [textEl(text)],
})

const entry: OutlinePage = {
  title: 'Where the margin went',
  type: 'content',
  layout: 'three_column_cards',
  brief: 'Three cards: fuel up 31 percent, wages up 18 percent, spot rates down 22 percent.',
  image_queries: ['container port cranes at dawn'],
}

function stagedPage(extra: Record<string, unknown>, texts: string[], withImage = false) {
  const raw = {
    ...extra,
    background: '#0E1A2B',
    elements: [
      ...texts.map((t, i) => textEl(t, { y: 80 + i * 120 })),
      { type: 'shape', shape: 'rect', x: 80, y: 600, w: 200, h: 40, fill: '#1F3A5F' },
      ...(withImage
        ? [{ type: 'image', url: 'https://example.com/photo.png', x: 900, y: 80, w: 300, h: 300 }]
        : []),
    ],
  }
  const parsed = parsePageSpec(JSON.stringify(raw), undefined, undefined, { localImages: true })
  if (!parsed.ok) throw new Error(parsed.error)
  return { raw, spec: parsed.spec }
}

describe('parseDeckSpec refusals', () => {
  it('rejects an oversized payload before parsing it', () => {
    const raw = `{"pages":[{"elements":[{"type":"text","text":"${'x'.repeat(MAX_DECK_SPEC_RAW_CHARS)}"}]}]}`
    expect(parseDeckSpec(raw)).toMatchObject({
      ok: false,
      error: expect.stringContaining('too large'),
    })
    const local = parseDeckSpec(raw, { localImages: true })
    expect(local.ok || !local.error.includes('too large')).toBe(true)
  })

  it('rejects invalid JSON', () => {
    expect(parseDeckSpec('not json')).toMatchObject({
      ok: false,
      error: expect.stringContaining('invalid JSON'),
    })
  })

  it('rejects a document without a pages array', () => {
    expect(parseDeckSpec('{"background":"#0E1A2B"}')).toMatchObject({
      ok: false,
      error: expect.stringContaining('expected { "pages"'),
    })
  })

  it('rejects an empty pages array', () => {
    expect(parseDeckSpec('{"pages":[]}')).toMatchObject({
      ok: false,
      error: expect.stringContaining('empty'),
    })
  })

  it('rejects more pages than the deck limit', () => {
    const raw = JSON.stringify({ pages: new Array(61).fill(validPage()) })
    expect(parseDeckSpec(raw)).toMatchObject({
      ok: false,
      error: expect.stringContaining('too many pages'),
    })
  })

  it('refuses when no page survives validation', () => {
    const raw = JSON.stringify({
      pages: [{ background: '#0E1A2B', elements: [] }, { background: '#0E1A2B' }],
    })
    const r = parseDeckSpec(raw)
    expect(r.ok).toBe(false)
    if (r.ok) return
    expect(r.error).toContain('no valid pages')
  })

  it('keeps valid pages and reports the dropped ones', () => {
    const raw = JSON.stringify({
      pages: [validPage('First page wins'), { background: '#0E1A2B', elements: [] }],
    })
    const r = parseDeckSpec(raw)
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.spec.pages).toHaveLength(1)
    expect(r.issues).toHaveLength(1)
    expect(r.issues[0]).toMatchObject({ page: 1, error: expect.stringContaining('elements') })
  })

  it('accepts a bare array and a single page object', () => {
    const bare = parseDeckSpec(JSON.stringify([validPage('Bare page wins')]))
    expect(bare.ok).toBe(true)
    if (!bare.ok) return
    expect(bare.spec.pages).toHaveLength(1)

    const single = parseDeckSpec(JSON.stringify(validPage('Single page wins')))
    expect(single.ok).toBe(true)
    if (!single.ok) return
    expect(single.spec.pages).toHaveLength(1)
  })
})

describe('staged-deck QA gate: outline agreement', () => {
  it('passes a page that echoes its outline entry', () => {
    const p = stagedPage(
      { title: entry.title, type: 'content', layout: 'three_column_cards' },
      ['Where the margin went', 'Fuel up 31 percent'],
      true,
    )
    expect(checkPageAgainstOutline(p.raw, p.spec, entry, 1)).toEqual([])
  })

  it('errors when echoed type or layout disagrees with the outline', () => {
    const p = stagedPage(
      { title: entry.title, type: 'data', layout: 'hero_big_number' },
      ['Where the margin went', 'Fuel up 31 percent'],
      true,
    )
    const issues = checkPageAgainstOutline(p.raw, p.spec, entry, 1)
    expect(issues.map((i) => i.level)).toEqual(['error', 'error'])
    expect(issues[0]!.message).toContain('type "data" is not outline pages[1]')
    expect(issues[1]!.message).toContain('layout "hero_big_number"')
  })

  it('errors on filler in the staged text and only points at a stand-in word', () => {
    const levels = (line: string) => {
      const p = stagedPage({ title: entry.title }, ['Where the margin went', line], true)
      return checkPageAgainstOutline(p.raw, p.spec, entry, 1).map((i) => i.level)
    }
    expect(levels('Growth of XX% here')).toEqual(['error'])
    expect(levels('Churn: N/A (not disclosed)')).toEqual(['warning'])
  })

  it('warns when the outline title is missing and when a planned photo is absent', () => {
    const p = stagedPage({}, ['Costs went up across every lane'])
    expect(checkPageAgainstOutline(p.raw, p.spec, entry, 1)).toEqual([
      { page: 1, level: 'warning', message: expect.stringContaining('does not appear') },
      { page: 1, level: 'warning', message: expect.stringContaining('plans 1 photo(s)') },
    ])
  })
})

describe('staged-deck QA gate: palette agreement', () => {
  it('collects palette colors and passes an on-palette page', () => {
    const palette = stylePalette(
      '- Backgrounds: main #0e1a2b, cards #1F3A5F\n- Text: #F5F5F5\nplain words',
    )
    expect([...palette]).toEqual(['#0E1A2B', '#1F3A5F', '#F5F5F5'])
    const p = stagedPage({}, ['On palette page'])
    expect(pageColors(p.spec)).toEqual(['#0E1A2B', '#F5F5F5', '#1F3A5F'])
    expect(offPaletteColors(p.spec, palette)).toEqual([])
  })

  it('flags colors the style sheet never names', () => {
    const p = stagedPage({}, ['Off palette page'])
    p.spec.elements.push({
      type: 'shape',
      shape: 'rect',
      x: 0,
      y: 0,
      w: 10,
      h: 10,
      fill: '#FF0000',
    })
    expect(offPaletteColors(p.spec, new Set(['#0E1A2B', '#F5F5F5', '#1F3A5F']))).toEqual([
      '#FF0000',
    ])
  })

  it('always allows white and black and skips the check without a palette', () => {
    const p = stagedPage({}, ['Neutral page'])
    p.spec.elements.push({
      type: 'shape',
      shape: 'rect',
      x: 0,
      y: 0,
      w: 10,
      h: 10,
      fill: '#FFFFFF',
    })
    expect(offPaletteColors(p.spec, new Set(['#0E1A2B']))).toEqual(
      expect.arrayContaining(['#F5F5F5', '#1F3A5F']),
    )
    expect(offPaletteColors(p.spec, new Set(['#0E1A2B']))).not.toContain('#FFFFFF')
    expect(offPaletteColors(p.spec, new Set())).toEqual([])
  })
})

describe('deck spec slide size', () => {
  const page = { elements: [textEl('Portrait page', { x: 40, y: 900, w: 700, h: 60 })] }

  it('validates pages against the canvas of the size and builds the deck at it', async () => {
    const parsed = parseDeckSpec(JSON.stringify({ size: [794, 1123], pages: [page] }))
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.spec.size).toEqual({ cx: 794 * 9525, cy: 1123 * 9525 })
    expect(parsed.spec.pages[0]!.elements[0]).toMatchObject({ y: 900 })
    const { bytes } = await buildDeckPptx(parsed.spec, { fetchImage: async () => null })
    const opened = await openPptx(bytes)
    expect(opened.deck.size).toEqual({ cx: 794 * 9525, cy: 1123 * 9525 })
    expect(opened.deck.slides[0]!.elements[0]!.transform.offset).toMatchObject({
      x: 40 * 9525,
      y: 900 * 9525,
    })
  })

  it('keeps 16:9 without a size, where the same element lies below the canvas', () => {
    const parsed = parseDeckSpec(JSON.stringify({ pages: [page] }))
    expect(parsed.ok).toBe(false)
  })

  it('ignores a size a pptx cannot store', () => {
    const parsed = parseDeckSpec(
      JSON.stringify({ size: [20, 20], pages: [{ elements: [textEl('Title')] }] }),
    )
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.spec.size).toBeUndefined()
  })
})

describe('page fields outside the canvas', () => {
  const text = (t: string, extra = '') =>
    `{"type":"text","x":80,"y":80,"w":600,"h":60,"paragraphs":[{"runs":[{"text":"${t}","sizePt":20}${extra}]}]}`
  const deck = `{"pages":[
    {"notes":"Open with the number.\\nPause.","transition":"fade","elements":[${text('One')}]},
    {"notes":"Second page notes","transition":"push","elements":[${text('Two', ',{"text":"2","field":"slideNumber"}')}]},
    {"transition":"swirl","elements":[${text('Three')}]}
  ]}`

  it('notes, transition and the slide number field reach every slide of the built deck', async () => {
    const parsed = parseDeckSpec(deck)
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.issues).toEqual([
      { page: 2, warnings: [expect.stringContaining('unknown transition "swirl"')] },
    ])
    const { bytes } = await buildDeckPptx(parsed.spec, { fetchImage: async () => null })
    const opened = await openPptx(bytes)
    const slides = opened.deck.slides
    expect(slides.map((s) => getSlideNotes(opened.archive, s.path))).toEqual([
      'Open with the number.\nPause.',
      'Second page notes',
      '',
    ])
    expect(slides.map((s) => getSlideTransition(s))).toEqual(['fade', 'push', 'none'])
    expect(opened.archive.readText(slides[1]!.path)).toMatch(/<a:fld [^>]*type="slidenum"/)
  })

  it('takes the share and bubble chart kinds and pairs the bubble series', () => {
    const chart = (kind: string, series: string) =>
      `{"type":"chart","chart":"${kind}","x":80,"y":160,"w":640,"h":400,"horizontal":true,"categories":["1","2"],"series":[${series}]}`
    const s = '{"name":"a","values":[1,2]}'
    const parsed = parsePageSpec(
      `{"elements":[${chart('barPercentStacked', `${s},${s}`)},${chart('areaStacked', s)},${chart('bubble', `${s},${s},${s}`)},${chart('bubble', s)}]}`,
    )
    if (!parsed.ok) throw new Error(parsed.error)
    const charts = parsed.spec.elements.filter((e) => e.type === 'chart')
    expect(charts.map((c) => [c.chart, c.series.length, c.horizontal ?? false])).toEqual([
      ['barPercentStacked', 2, true],
      ['areaStacked', 1, false],
      ['bubble', 2, false],
    ])
    expect(parsed.warnings.filter((w) => w.includes('bubble'))).toHaveLength(2)
  })
})

describe('what a page after the first references', () => {
  it('a chart and a link on page 2 land in the deck with their parts', async () => {
    const title =
      '{"type":"text","x":80,"y":40,"w":600,"h":60,"paragraphs":[{"runs":[{"text":"T","sizePt":20,"link":"https://example.com/a"}]}]}'
    const chart =
      '{"type":"chart","chart":"bar","x":80,"y":160,"w":640,"h":400,"categories":["a","b"],"series":[{"name":"s","values":[1,2]}]}'
    const parsed = parseDeckSpec(
      `{"pages":[{"elements":[${title},${chart}]},{"elements":[${title},${chart}]}]}`,
    )
    if (!parsed.ok) throw new Error(parsed.error)
    const { bytes } = await buildDeckPptx(parsed.spec, { fetchImage: async () => null })
    const { archive, deck } = await openPptx(bytes)
    const charts = new Set<string>()
    for (const slide of deck.slides) {
      const xml = archive.readText(slide.path)!
      const rels = archive.readRels(slide.path)
      const ids = [...xml.matchAll(/\sr:id="([^"]+)"/g)].map((m) => m[1]!)
      expect(ids).toHaveLength(2)
      for (const id of ids) expect(rels.get(id), `${slide.path} ${id}`).toBeDefined()
      const chartRel = [...rels.values()].find((r) => r.type.endsWith('/chart'))!
      const chartPath = `ppt/charts/${chartRel.target.split('/').pop()}`
      expect(archive.has(chartPath)).toBe(true)
      charts.add(chartPath)
      const book = [...archive.readRels(chartPath).values()].find((r) =>
        r.type.endsWith('/package'),
      )
      expect(book && archive.has(`ppt/embeddings/${book.target.split('/').pop()}`)).toBe(true)
      expect([...rels.values()].some((r) => r.targetMode === 'External')).toBe(true)
    }
    expect(charts.size).toBe(2)
    expect(archive.readText('[Content_Types].xml')!.match(/drawingml\.chart\+xml/g)).toHaveLength(2)
  })
})

describe('ids of a merged page', () => {
  it('a picture, a chart and a link on page 2 each keep their own relationship', async () => {
    const png = Uint8Array.from(
      atob(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
      ),
      (c) => c.charCodeAt(0),
    )
    const page = `{"elements":[
      {"type":"chart","chart":"bar","x":80,"y":160,"w":400,"h":300,"categories":["a"],"series":[{"name":"s","values":[1]}]},
      {"type":"text","x":80,"y":40,"w":600,"h":60,"paragraphs":[{"runs":[{"text":"T","sizePt":20,"link":"https://example.com/a"}]}]},
      {"type":"image","url":"https://example.com/p.png","x":600,"y":160,"w":200,"h":200},
      {"type":"image","url":"https://example.com/q.png","x":820,"y":160,"w":200,"h":200}
    ]}`
    const parsed = parseDeckSpec(`{"pages":[${page},${page}]}`)
    if (!parsed.ok) throw new Error(parsed.error)
    const { bytes } = await buildDeckPptx(parsed.spec, {
      fetchImage: async () => ({ bytes: png, ext: 'png' }),
    })
    const { archive, deck } = await openPptx(bytes)
    const slide = deck.slides[1]!
    const xml = archive.readText(slide.path)!
    const rels = archive.readRels(slide.path)
    const kindOf = (attr: string, tag: string) =>
      [...xml.matchAll(new RegExp(`<${tag}\\b[^>]*\\sr:${attr}="([^"]+)"`, 'g'))].map((m) =>
        rels.get(m[1]!)?.type.split('/').pop(),
      )
    expect(kindOf('embed', 'a:blip')).toEqual(['image', 'image'])
    expect(kindOf('id', 'c:chart')).toEqual(['chart'])
    expect(kindOf('id', 'a:hlinkClick')).toEqual(['hyperlink'])
  })
})
