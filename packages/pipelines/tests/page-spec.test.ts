import JSZip from 'jszip'
/**
 * Local page generation: LLM spec JSON → parse/validate → build a one-slide
 * pptx directly with pptx-engine primitives. The build tests reopen the bytes
 * with openPptx and assert on the parsed model (true roundtrip, no mocks).
 */
import { describe, it, expect } from 'vitest'
import { parseLenientJson } from '../src/slides/lenient-json'
import {
  openPptx,
  type ChartElement,
  type PictureElement,
  type TableElement,
  type TextElement,
} from '@genoffice/pptx-engine'
import { buildRenderSlide, HeuristicMetrics } from '@genoffice/pptx-render'
import { reviewBuiltPage } from '../src/slides/page-audit'
import { parsePageSpec, buildPagePptx, type PageSpec } from '../src/slides/page-spec'

// 1x1 red PNG
const PNG_1PX = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
  ),
  (c) => c.charCodeAt(0),
)

const textSpec = (text: string, extra: Record<string, unknown> = {}) => ({
  type: 'text',
  x: 80,
  y: 60,
  w: 800,
  h: 90,
  paragraphs: [{ runs: [{ text, sizePt: 32, bold: true, color: '#112233' }] }],
  ...extra,
})

describe('parsePageSpec', () => {
  it('accepts fenced JSON with junk around it', () => {
    const raw =
      'Here is the design:\n```json\n{"background":"#0E1A2B","elements":[' +
      JSON.stringify(textSpec('Hello')) +
      ']}\n```\nDone.'
    const r = parsePageSpec(raw)
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.spec.background).toBe('#0E1A2B')
    expect(r.spec.elements).toHaveLength(1)
  })

  it('stops at the spec when the trailing prose carries a brace', () => {
    // A brace in the run text and a brace in the model's sign-off: the spec
    // itself is intact, so neither may decide where the JSON ends.
    const raw =
      'Here is the design:\n```json\n{"background":"#0E1A2B","elements":[' +
      JSON.stringify(textSpec('Close } brace')) +
      ']}\n```\nLet me know if you want changes {x}'
    const r = parsePageSpec(raw)
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.spec.background).toBe('#0E1A2B')
    expect(r.spec.elements).toHaveLength(1)
  })

  it('repairs a low-9 opening quote closed with a plain " (Hungarian copy)', () => {
    // Shape measured from glm-5.3-flash: „…" with an ASCII closer, followed by : or ,
    const raw = JSON.stringify({
      background: '#0E1A2B',
      elements: [textSpec('Kiemelt: a „hónap meglepetése": füzet, az „EcoLine", a sláger')],
    }).replace(/\\"/g, '"')
    expect(() => JSON.parse(raw)).toThrow()
    const r = parsePageSpec(raw)
    expect(r.ok).toBe(true)
    if (!r.ok) return
    const el = r.spec.elements[0] as { paragraphs: Array<{ runs: Array<{ text: string }> }> }
    expect(el.paragraphs[0]!.runs[0]!.text).toBe(
      'Kiemelt: a „hónap meglepetése": füzet, az „EcoLine", a sláger',
    )
  })

  it('rejects output without a usable JSON object', () => {
    expect(parsePageSpec('sorry, I cannot').ok).toBe(false)
    expect(parsePageSpec('{"elements":[]}').ok).toBe(false)
    const bad = parsePageSpec('{"elements":[{"type":"text","x":0,"y":0,"w":100,"h":40}]}')
    expect(bad.ok).toBe(false) // text without any runs → all elements dropped
  })

  it('clamps out-of-canvas boxes and drops vanishing ones with warnings', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          { ...textSpec('kept'), x: 1200, w: 400 }, // clamped to 80px wide
          { ...textSpec('gone'), x: 5000, y: 5000 },
          { type: 'shape', shape: 'rect', x: 0, y: 0, w: 100, h: 100, fill: '#FFF' },
        ],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.spec.elements).toHaveLength(2)
    const kept = r.spec.elements[0]!
    expect(kept.x + kept.w).toBeLessThanOrEqual(1280)
    expect(r.warnings.some((w) => w.includes('outside'))).toBe(true)
    // #FFF expands to #FFFFFF
    expect((r.spec.elements[1] as { fill?: string }).fill).toBe('#FFFFFF')
  })

  it('falls back to rect for unknown shapes and drops invisible ones', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          { type: 'shape', shape: 'wavyMagicBlob', x: 0, y: 0, w: 10, h: 10, fill: '#123456' },
          { type: 'shape', shape: 'rect', x: 0, y: 0, w: 10, h: 10 }, // no fill/stroke → dropped
          { type: 'image', url: 'ftp://nope', x: 0, y: 0, w: 10, h: 10 }, // bad scheme → dropped
          textSpec('t'),
        ],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.spec.elements).toHaveLength(2)
    expect((r.spec.elements[0] as { shape: string }).shape).toBe('rect')
  })

  it('accepts and normalizes uppercase HTTP(S) image URL schemes', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          { type: 'image', url: 'HTTPS://example.com/a.png', x: 0, y: 0, w: 10, h: 10 },
          { type: 'image', url: 'HtTp://example.com/b.png', x: 10, y: 0, w: 10, h: 10 },
        ],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.spec.elements.map((el) => (el.type === 'image' ? el.url : undefined))).toEqual([
      'https://example.com/a.png',
      'http://example.com/b.png',
    ])
  })

  it('keeps boolean flipH/flipV on shapes and drops other values', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          {
            type: 'shape',
            shape: 'line',
            x: 0,
            y: 0,
            w: 100,
            h: 60,
            stroke: { color: '#fff' },
            flipV: true,
            flipH: 'yes',
          },
        ],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    const el = r.spec.elements[0] as { flipV?: boolean; flipH?: boolean }
    expect(el.flipV).toBe(true)
    expect(el.flipH).toBeUndefined()
  })
})

describe('parsePageSpec near-duplicate text', () => {
  const box = (text: string, y: number) => ({
    type: 'text',
    x: 80,
    y,
    w: 800,
    h: 40,
    paragraphs: [{ runs: [{ text, sizePt: 14 }] }],
  })

  /** Both phrasings the advice uses: "near-duplicate text" and "identical text". */
  const dupWarnings = (warnings: string[]): string[] =>
    warnings.filter((w) => w.includes('duplicate') || w.includes('identical text'))

  it('warns when two boxes restate each other (a subtitle repeating the chart caption)', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          box(
            '\u793a\u4f8b\u4ea7\u54c1\u5e74\u5ea6\u51fa\u8d27\u91cf\uff08\u4e07\u53f0\uff09\u53ca\u5168\u7403\u8d8b\u52bf\uff0c2023 \u2013 2026',
            60,
          ),
          box(
            '\u793a\u4f8b\u4ea7\u54c1\u5e74\u5ea6\u51fa\u8d27\u91cf \u00b7 \u4e07\u53f0\uff08\u6570\u636e\u6765\u6e90\uff09',
            100,
          ),
          box('Insight: growth cooled to +20% in 2025', 140),
        ],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.spec.elements).toHaveLength(3) // kept: advice only
    expect(r.warnings).toHaveLength(1)
    expect(r.warnings[0]).toContain('elements 0 and 1: near-duplicate text')
  })

  it('leaves a series alone: texts that differ only in a number or a sign', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          box('Precondition 1', 60),
          box('Precondition 2', 120),
          box('Pending as on 01.04.2025', 180),
          box('Pending as on 01.04.2026', 240),
          box('Pending \u226421 days', 300),
          box('Pending >21 days', 360),
          box('+ No endorsement', 420),
          box('- No endorsement', 480),
        ],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(dupWarnings(r.warnings)).toEqual([])
  })

  it('still warns when only one of the two carries a number', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [box('Shipments by region', 60), box('Shipments by region, 2026', 120)],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(dupWarnings(r.warnings)).toHaveLength(1)
  })

  it('warns on identical text, ignoring case, spaces and punctuation', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          box('Quarterly revenue by region', 60),
          box('QUARTERLY REVENUE, BY REGION.', 400),
        ],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.warnings[0]).toContain('identical text')
  })

  it('stays quiet for short labels and texts that merely share a few leading words', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          box('2025', 60),
          box('2025', 100),
          box('In 2025 the compact model outsold the classic line for the first time', 140),
          box('In 2025 over half of the category moved to the compact model', 180),
          box('Revenue', 220),
          box('Revenue per user', 260),
        ],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.warnings).toEqual([])
  })

  it('ignores duplicate text among elements the parse discarded', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          box('Quarterly revenue by region and channel', 60),
          // same text, but pushed off-canvas and dropped before any advice runs
          { ...box('Quarterly revenue by region and channel', 60), x: 99999 },
        ],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.spec.elements).toHaveLength(1)
    expect(dupWarnings(r.warnings)).toEqual([])
  })

  it('names the model element numbers, not positions in the retained set', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          { ...box('Quarterly revenue by region and channel', 60), x: 99999 },
          box('Quarterly revenue by region and channel', 60),
          box('QUARTERLY REVENUE, BY REGION AND CHANNEL.', 100),
        ],
      }),
    )
    expect(r.ok).toBe(true)
    if (!r.ok) return
    // Raw indices 1 and 2 are retained and duplicate; the dropped index 0 is not
    // position 0 in the kept set, so the advice must still say 1 and 2.
    const dupes = r.warnings.filter((w) => w.includes('identical text'))
    expect(dupes).toHaveLength(1)
    expect(dupes[0]).toContain('elements 1 and 2: identical text')
  })

  it('keeps duplicate analysis bounded when a spec is mostly discarded', () => {
    const dup = 'Quarterly revenue by region and channel'
    // Thousands of elements past the canvas are discarded, and they all duplicate
    // one another: only the first survives, so the pairwise pass must not scale
    // with the raw input. Quadratic over the raw array also emits ~millions of
    // warnings, so the count below is the real regression signal.
    const elements = [
      box(dup, 60),
      ...Array.from({ length: 4000 }, (_x, i) => ({ ...box(dup, 60), x: 99999 + i })),
    ]
    const started = performance.now()
    const r = parsePageSpec(JSON.stringify({ elements }))
    const elapsed = performance.now() - started
    expect(r.ok).toBe(true)
    if (!r.ok) return
    expect(r.spec.elements).toHaveLength(1)
    expect(dupWarnings(r.warnings)).toEqual([])
    expect(elapsed).toBeLessThan(2000)
  })
})

describe('buildPagePptx', () => {
  const noImages = { fetchImage: async () => null }

  it('builds text/shape/background into a reopenable one-slide pptx', async () => {
    const spec: PageSpec = {
      background: '#0E1A2B',
      elements: [
        {
          type: 'shape',
          shape: 'roundRect',
          x: 80,
          y: 200,
          w: 400,
          h: 200,
          fill: '#FFFFFF14',
          stroke: { color: '#3B82F6', widthPt: 1 },
        },
        {
          type: 'text',
          x: 80,
          y: 60,
          w: 800,
          h: 90,
          paragraphs: [
            {
              align: 'left',
              lineSpacingPct: 110,
              runs: [{ text: 'Quarterly Wins', sizePt: 36, bold: true, color: '#FFFFFF' }],
            },
          ],
        },
      ],
    }
    const { bytes, imageFailures } = await buildPagePptx(spec, noImages)
    expect(imageFailures).toEqual([])
    const opened = await openPptx(bytes)
    expect(opened.deck.slides).toHaveLength(1)
    const slide = opened.deck.slides[0]!
    // The full-bleed background rect is promoted to the slide background at build time
    const texts = slide.elements.filter((e): e is TextElement => e.type === 'text')
    const shapes = slide.elements.filter((e) => e.type === 'shape')
    expect(shapes.length).toBeGreaterThanOrEqual(1)
    expect(texts).toHaveLength(1)
    // generated text boxes grow with edits like PowerPoint's own
    expect(texts[0]!.text!.autofit).toBe('resize')
    const run = texts[0]!.text!.paragraphs[0]!.runs[0]!
    expect(run.text).toBe('Quarterly Wins')
    expect(run.bold).toBe(true)
    expect(run.fontSize).toBe(36)
    // 80px at the deck's 1280px-wide canvas = 80 * 9525 EMU
    expect(texts[0]!.transform.offset.x).toBe(80 * 9525)
  })

  it('adds images with cover-crop and reports failed downloads without failing the page', async () => {
    const spec: PageSpec = {
      elements: [
        { type: 'image', url: 'https://ok.example/a.png', x: 0, y: 0, w: 640, h: 720 },
        { type: 'image', url: 'https://dead.example/b.png', x: 640, y: 0, w: 640, h: 720 },
        { type: 'text', x: 100, y: 100, w: 400, h: 60, paragraphs: [{ runs: [{ text: 'cap' }] }] },
      ],
    }
    const { bytes, imageFailures } = await buildPagePptx(spec, {
      fetchImage: async (url) =>
        url.includes('ok.example') ? { bytes: PNG_1PX, ext: 'png' } : null,
      imageDims: () => ({ width: 200, height: 100 }),
    })
    expect(imageFailures).toEqual(['https://dead.example/b.png'])
    const opened = await openPptx(bytes)
    const pics = opened.deck.slides[0]!.elements.filter(
      (e): e is PictureElement => e.type === 'picture',
    )
    expect(pics).toHaveLength(1)
    // 200x100 source into a 640x720 portrait frame → horizontal crop applied
    expect(pics[0]!.srcRect?.l ?? 0).toBeGreaterThan(0)
  })
})

describe('buildPagePptx heavy cover crop', () => {
  const deps = (width: number, height: number) => ({
    fetchImage: async () => ({ bytes: PNG_1PX, ext: 'png' }),
    imageDims: () => ({ width, height }),
  })

  it('warns when the box keeps less than half of the picture, and still lands it', async () => {
    const spec: PageSpec = {
      elements: [
        { type: 'image', url: 'https://ok.example/product.jpg', x: 96, y: 504, w: 314, h: 96 },
      ],
    }
    const { bytes, imageFailures, imageWarnings } = await buildPagePptx(spec, deps(1200, 1500))
    expect(imageFailures).toEqual([])
    expect(imageWarnings).toHaveLength(1)
    expect(imageWarnings[0]).toContain('https://ok.example/product.jpg')
    expect(imageWarnings[0]).toContain('only 24%')
    expect(imageWarnings[0]).toContain('top and bottom')
    const opened = await openPptx(bytes)
    expect(opened.deck.slides[0]!.elements.some((e) => e.type === 'picture')).toBe(true)
  })

  it('passes the square-photo-in-a-16:9-banner case (56% kept) and exact fits', async () => {
    const banner: PageSpec = {
      elements: [{ type: 'image', url: 'https://ok.example/a.png', x: 0, y: 0, w: 1280, h: 720 }],
    }
    expect((await buildPagePptx(banner, deps(1024, 1024))).imageWarnings).toEqual([])
    expect((await buildPagePptx(banner, deps(1920, 1080))).imageWarnings).toEqual([])
  })
})

describe('buildPagePptx chart text', () => {
  const chart = (extra: Record<string, unknown> = {}) => ({
    type: 'chart',
    chart: 'bar',
    x: 80,
    y: 200,
    w: 600,
    h: 360,
    categories: ['A', 'B', 'C'],
    series: [{ name: 'Rate', values: [17, 18.8, 35.3] }],
    ...extra,
  })
  const label = (color: string) => ({
    type: 'text',
    x: 80,
    y: 60,
    w: 800,
    h: 60,
    paragraphs: [{ runs: [{ text: 'Duties by maker in 2024', sizePt: 28, color }] }],
  })
  async function chartXml(elements: unknown[]): Promise<string> {
    const parsed = parsePageSpec(JSON.stringify({ background: '#0B1220', elements }))
    if (!parsed.ok) throw new Error(parsed.error)
    const { bytes } = await buildPagePptx(parsed.spec, { fetchImage: async () => null })
    const zip = await JSZip.loadAsync(bytes)
    const part = Object.keys(zip.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!
    return zip.file(part)!.async('string')
  }
  const TEXT = (hex: string) =>
    `<a:defRPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></a:defRPr>`

  it('sets the chart text in the color most of the page text is in', async () => {
    const xml = await chartXml([label('#E6EDF7'), chart()])
    expect(xml).toContain(TEXT('E6EDF7'))
    expect(xml.indexOf('<c:txPr>')).toBeGreaterThan(xml.indexOf('</c:chart>'))
    const titled = await chartXml([label('#E6EDF7'), chart({ title: 'Duty rates' })])
    expect(titled).toContain(`<a:p><a:pPr>${TEXT('E6EDF7')}</a:pPr><a:r><a:t>Duty rates</a:t>`)
  })

  it('takes the chart color when it gives one, and none on a page without colored text', async () => {
    expect(await chartXml([label('#E6EDF7'), chart({ color: '#00d1b2' })])).toContain(
      TEXT('00D1B2'),
    )
    expect(await chartXml([chart()])).not.toContain('<c:txPr>')
  })

  it('colors the bars of a single series one by one', async () => {
    const xml = await chartXml([chart({ colors: ['#00D1B2', '#00D1B2', '#3B82F6'] })])
    expect(xml.match(/<c:dPt>/g)).toHaveLength(3)
    expect(xml).toContain(
      '<c:idx val="2"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="3B82F6"/>',
    )
  })
})

describe('buildPagePptx text-box height fix', () => {
  const deps = { fetchImage: async () => null, fontMetrics: new HeuristicMetrics() }
  const EMU_PER_PX = 9525
  const px = (emu: number) => emu / EMU_PER_PX
  const bigTitle = (extra: Record<string, unknown> = {}) => ({
    type: 'text' as const,
    x: 100,
    y: 100,
    w: 600,
    h: 30,
    paragraphs: [
      {
        runs: [
          { text: '\u793a\u4f8b\u6807\u9898\u6587\u672c\u516b\u5b57', sizePt: 40, bold: true },
        ],
      },
    ],
    ...extra,
  })
  // 40pt = 53.33px glyphs on the default 1.2em line box → one line ≈ 64px
  const oneLinePx = 40 * (96 / 72) * 1.2

  it('grows an undersized top-anchored box to the measured content height', async () => {
    const { bytes } = await buildPagePptx({ elements: [bigTitle()] }, deps)
    const opened = await openPptx(bytes)
    const el = opened.deck.slides[0]!.elements.find((e): e is TextElement => e.type === 'text')!
    expect(px(el.transform.offset.cy)).toBeCloseTo(oneLinePx, 0)
    // Top anchor: the box only grows downward, glyphs don't move
    expect(el.transform.offset.y).toBe(100 * EMU_PER_PX)
  })

  it('shifts a middle-anchored box up so the rendered glyphs stay in place', async () => {
    const { bytes } = await buildPagePptx({ elements: [bigTitle({ valign: 'middle' })] }, deps)
    const opened = await openPptx(bytes)
    const el = opened.deck.slides[0]!.elements.find((e): e is TextElement => e.type === 'text')!
    expect(px(el.transform.offset.cy)).toBeCloseTo(oneLinePx, 0)
    expect(px(el.transform.offset.y)).toBeCloseTo(100 - (oneLinePx - 30) / 2, 0)
  })

  it('leaves tall-enough boxes and undersized shape labels untouched', async () => {
    const spec: PageSpec = {
      elements: [
        bigTitle({ h: 100 }),
        {
          type: 'shape',
          shape: 'roundRect',
          x: 100,
          y: 400,
          w: 600,
          h: 30,
          fill: '#FFFFFF',
          paragraphs: [
            { runs: [{ text: '\u793a\u4f8b\u6807\u9898\u6587\u672c\u516b\u5b57', sizePt: 40 }] },
          ],
        },
      ],
    }
    const { bytes } = await buildPagePptx(spec, deps)
    const opened = await openPptx(bytes)
    const slide = opened.deck.slides[0]!
    const text = slide.elements.find((e): e is TextElement => e.type === 'text')!
    const shape = slide.elements.find((e) => e.type === 'shape')!
    // Content (≈64px) fits the 100px box → no change; shape height is design intent
    expect(text.transform.offset.cy).toBe(100 * EMU_PER_PX)
    expect(shape.transform.offset.cy).toBe(30 * EMU_PER_PX)
  })

  it('skips the fix entirely when no font metrics are injected', async () => {
    const { bytes } = await buildPagePptx(
      { elements: [bigTitle()] },
      { fetchImage: async () => null },
    )
    const opened = await openPptx(bytes)
    const el = opened.deck.slides[0]!.elements.find((e): e is TextElement => e.type === 'text')!
    expect(el.transform.offset.cy).toBe(30 * EMU_PER_PX)
  })
})

describe('buildPagePptx shape flip', () => {
  it('writes flipV on a line into the saved pptx (bottom-left to top-right)', async () => {
    const spec: PageSpec = {
      elements: [
        {
          type: 'shape',
          shape: 'line',
          x: 40,
          y: 40,
          w: 400,
          h: 200,
          stroke: { color: '#0070C0', widthPt: 2 },
          flipV: true,
        },
      ],
    }
    const { bytes } = await buildPagePptx(spec, { fetchImage: async () => null })
    const opened = await openPptx(bytes)
    const el = opened.deck.slides[0]!.elements.find(
      (e) => (e as TextElement).presetGeometry === 'line',
    ) as TextElement | undefined
    expect(el?.transform.flipV).toBe(true)
    expect(el?.anchor.originalXml).toContain('flipV="1"')
  })

  const rule = (box: Record<string, number>, shape = 'line') => ({
    type: 'shape',
    shape,
    ...box,
    stroke: { color: '#0070C0', widthPt: 1 },
  })

  it('keeps a horizontal and a vertical rule: a line whose box has no height or no width', async () => {
    const parsed = parsePageSpec(
      JSON.stringify({
        elements: [
          rule({ x: 80, y: 668, w: 1120, h: 0 }),
          rule({ x: 602, y: 218, w: 0, h: 292 }),
          rule({ x: 0, y: 0, w: 0, h: 720 }, 'lineArrow'),
        ],
      }),
    )
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.warnings).toEqual([])
    expect(parsed.spec.elements.map((e) => [e.x, e.y, e.w, e.h])).toEqual([
      [80, 668, 1120, 0],
      [602, 218, 0, 292],
      [0, 0, 0, 720],
    ])

    const { bytes } = await buildPagePptx(parsed.spec, { fetchImage: async () => null })
    const opened = await openPptx(bytes)
    const slide = opened.deck.slides[0]!
    const lines = slide.elements.filter((e) =>
      ['line', 'straightConnector1'].includes((e as TextElement).presetGeometry ?? ''),
    )
    expect(lines).toHaveLength(3)
    const drawn = buildRenderSlide(slide, opened.deck.size, {
      fitWidthPx: 1280,
      metrics: new HeuristicMetrics(),
    }).nodes
    expect(drawn.map((n) => [Math.round(n.box.x), Math.round(n.box.y)])).toEqual([
      [80, 668],
      [602, 218],
      [0, 0],
    ])
    expect(Math.round(drawn[0]!.box.w)).toBe(1120)
    expect(drawn[0]!.box.h).toBeLessThan(1)
    expect(Math.round(drawn[1]!.box.h)).toBe(292)
    expect(drawn[1]!.box.w).toBeLessThan(1)
    expect(await reviewBuiltPage(bytes, parsed.spec)).toEqual({
      issues: [],
      notes: [],
      measured: 0,
    })
  })

  it('drops a line with no length, a rule off the canvas, and a flat box that is not a line', () => {
    const parsed = parsePageSpec(
      JSON.stringify({
        elements: [
          rule({ x: 80, y: 80, w: 400, h: 0 }),
          rule({ x: 100, y: 100, w: 0, h: 0 }),
          rule({ x: 80, y: 744, w: 1011, h: 0 }),
          rule({ x: -20, y: 100, w: 0, h: 300 }),
          { type: 'shape', shape: 'rect', x: 80, y: 300, w: 400, h: 0, fill: '#0070C0' },
        ],
      }),
    )
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.spec.elements).toHaveLength(1)
    expect(parsed.warnings).toEqual([
      'element 1: line without a length, dropped',
      'element 2: outside the 1280x720 canvas, dropped',
      'element 3: outside the 1280x720 canvas, dropped',
      'element 4: outside the 1280x720 canvas, dropped',
    ])
  })

  it('says when a shape dropped for having no fill or stroke took text with it', () => {
    const parsed = parsePageSpec(
      JSON.stringify({
        elements: [
          textSpec('Kept'),
          { type: 'shape', shape: 'rect', x: 80, y: 300, w: 400, h: 40 },
          {
            type: 'shape',
            shape: 'roundRect',
            x: 80,
            y: 400,
            w: 120,
            h: 28,
            paragraphs: [{ runs: [{ text: 'Label' }] }],
          },
        ],
      }),
    )
    if (!parsed.ok) throw new Error(parsed.error)
    expect(parsed.warnings).toEqual([
      'element 1: shape without fill or stroke, dropped',
      'element 2: shape without fill or stroke, dropped with its text',
    ])
  })
})

describe('page spec corner radius', () => {
  const card = (extra: Record<string, unknown>) =>
    JSON.stringify({
      elements: [
        {
          type: 'shape',
          shape: 'roundRect',
          x: 0,
          y: 0,
          w: 400,
          h: 200,
          fill: '#FFFFFF',
          ...extra,
        },
      ],
    })

  it('keeps a radius, caps it at half the short side and turns a rect with a radius into a roundRect', () => {
    const kept = parsePageSpec(card({ radius: 12 }))
    const capped = parsePageSpec(card({ radius: 500 }))
    const rect = parsePageSpec(card({ shape: 'rect', radius: 8 }))
    const ellipse = parsePageSpec(card({ shape: 'ellipse', radius: 8 }))
    if (!kept.ok || !capped.ok || !rect.ok || !ellipse.ok) throw new Error('parse failed')
    expect(kept.spec.elements[0]).toMatchObject({ shape: 'roundRect', radius: 12 })
    expect(capped.spec.elements[0]).toMatchObject({ radius: 100 })
    expect(rect.spec.elements[0]).toMatchObject({ shape: 'roundRect', radius: 8 })
    expect(ellipse.spec.elements[0]).not.toHaveProperty('radius')
  })

  it('writes the radius as the roundRect adjustment (share of the short side)', async () => {
    const parsed = parsePageSpec(card({ radius: 20 }))
    if (!parsed.ok) throw new Error('parse failed')
    const { bytes } = await buildPagePptx(parsed.spec, { fetchImage: async () => null })
    const opened = await openPptx(bytes)
    const el = opened.deck.slides[0]!.elements[0] as TextElement
    expect(el.anchor.originalXml).toContain('<a:gd name="adj" fmla="val 10000"/>')
  })
})

describe('page spec table', () => {
  const table = {
    type: 'table',
    x: 80,
    y: 200,
    w: 900,
    h: 240,
    sizePt: 12,
    color: '#222222',
    colWidths: [2, 1, 1],
    border: { color: '#DDDDDD', widthPt: 0.5 },
    rows: [
      [
        { text: 'Region', bold: true, fill: '#1F3A5F', color: '#FFFFFF' },
        { text: '2023', colSpan: 2, align: 'center' },
      ],
      ['North', 120, { paragraphs: [{ runs: [{ text: '135', sizePt: 14 }] }], valign: 'bottom' }],
      [{ text: 'Total', rowSpan: 1 }, '120', '135'],
    ],
  }

  it('accepts string, text and paragraph cells and fills unset run fields from the table defaults', () => {
    const r = parsePageSpec(JSON.stringify({ elements: [table] }))
    if (!r.ok) throw new Error(r.error)
    const t = r.spec.elements[0]!
    if (t.type !== 'table') throw new Error('not a table')
    expect(t.rows[0]![0]).toMatchObject({
      fill: '#1F3A5F',
      paragraphs: [{ runs: [{ text: 'Region', bold: true, sizePt: 12, color: '#FFFFFF' }] }],
    })
    expect(t.rows[0]![1]).toMatchObject({ colSpan: 2, paragraphs: [{ align: 'center' }] })
    expect(t.rows[1]![1]!.paragraphs[0]!.runs[0]).toMatchObject({ text: '120', color: '#222222' })
    expect(t.rows[1]![2]!.paragraphs[0]!.runs[0]!.sizePt).toBe(14)
    expect(t.rows[2]![0]).not.toHaveProperty('rowSpan')
  })

  it('drops a table without any cell text', () => {
    const r = parsePageSpec(
      JSON.stringify({ elements: [textSpec('Title'), { ...table, rows: [['', ''], ['']] }] }),
    )
    if (!r.ok) throw new Error(r.error)
    expect(r.spec.elements).toHaveLength(1)
    expect(r.warnings.join(' ')).toContain('table without any cell text')
  })

  it('builds a native table between the elements around it, with merges, shading and proportional columns', async () => {
    const r = parsePageSpec(
      JSON.stringify({ elements: [textSpec('Before'), table, textSpec('After', { y: 500 })] }),
    )
    if (!r.ok) throw new Error(r.error)
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const els = (await openPptx(bytes)).deck.slides[0]!.elements
    expect(els.map((e) => e.type)).toEqual(['text', 'table', 'text'])
    const t = els[1] as TableElement
    expect(t.rows).toHaveLength(3)
    expect(t.rows.every((row) => row.length === 3)).toBe(true)
    expect(t.colWidths[0]).toBe(t.colWidths[1]! * 2)
    expect(t.colWidths.reduce((a, b) => a + b, 0)).toBeCloseTo(900 * 9525, -2)
    expect(t.rows[0]![1]!.gridSpan).toBe(2)
    expect(t.rows[0]![2]!.merged).toBe(true)
    expect(t.rows[0]![0]!.text!.paragraphs[0]!.runs[0]!.text).toBe('Region')
    expect(t.anchor.originalXml).toContain('<a:srgbClr val="1F3A5F"/>')
    expect(t.anchor.originalXml).toContain('<a:lnL w="6350"')
  })
})

describe('page spec chart', () => {
  const chart = {
    type: 'chart',
    chart: 'bar',
    x: 80,
    y: 160,
    w: 640,
    h: 400,
    title: 'Revenue by quarter',
    categories: ['Q1', 'Q2', 'Q3'],
    series: [{ name: 'Revenue', values: [120, 135, 150] }],
    colors: ['#1a73e8'],
    legend: 'bottom',
    dataLabels: true,
    horizontal: true,
  }
  const parse = (extra: Record<string, unknown>) =>
    parsePageSpec(JSON.stringify({ elements: [textSpec('Title'), { ...chart, ...extra }] }))

  it('keeps a valid chart and its options', () => {
    const r = parse({})
    if (!r.ok) throw new Error(r.error)
    expect(r.spec.elements[1]).toMatchObject({
      type: 'chart',
      chart: 'bar',
      colors: ['#1A73E8'],
      legend: 'bottom',
      dataLabels: true,
      horizontal: true,
    })
  })

  it('drops an unknown kind, and a series with a missing value rather than plotting a made-up zero', () => {
    const unknown = parse({ chart: 'sankey' })
    const holes = parse({
      series: [
        { name: 'A', values: [1, null, 3] },
        { name: 'B', values: [4, 5, 6] },
      ],
    })
    const none = parse({ series: [{ name: 'A', values: ['n/a', 2, 3] }] })
    if (!unknown.ok || !holes.ok || !none.ok) throw new Error('parse failed')
    expect(unknown.spec.elements).toHaveLength(1)
    expect(holes.spec.elements[1]).toMatchObject({ series: [{ name: 'B', values: [4, 5, 6] }] })
    expect(none.spec.elements).toHaveLength(1)
    expect(none.warnings.join(' ')).toContain('chart needs categories')
  })

  it('ignores options that do not apply to the kind', () => {
    const r = parse({ chart: 'line', holeSizePct: 40 })
    if (!r.ok) throw new Error(r.error)
    expect(r.spec.elements[1]).not.toHaveProperty('horizontal')
    expect(r.spec.elements[1]).not.toHaveProperty('holeSizePct')
  })

  it('builds a native chart with its data, and later elements still land', async () => {
    const r = parsePageSpec(
      JSON.stringify({ elements: [chart, textSpec('Source: finance', { y: 600 })] }),
    )
    if (!r.ok) throw new Error(r.error)
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const opened = await openPptx(bytes)
    const els = opened.deck.slides[0]!.elements
    expect(els.map((e) => e.type)).toEqual(['chart', 'text'])
    const model = (els[0] as ChartElement).chart
    expect(model.categories).toEqual(['Q1', 'Q2', 'Q3'])
    expect(model.series[0]).toMatchObject({ name: 'Revenue', values: [120, 135, 150] })
    expect(opened.archive.readText('ppt/charts/chart1.xml')).toContain('barDir val="bar"')
  })
  it('a bar chart is set as the page says: no axis, bars touching, formatted labels inside them', async () => {
    const r = parse({
      labelPosition: 'insideEnd',
      numberFormat: ' 0"%" ',
      sizePt: 14,
      gridlines: true,
      valueAxis: false,
      gapPct: 40,
      overlapPct: 0,
      lineWidthPt: 3,
      sizes: 'x',
    })
    if (!r.ok) throw new Error(r.error)
    const el = r.spec.elements[1]!
    expect(el).toMatchObject({
      labelPosition: 'insideEnd',
      numberFormat: '0"%"',
      sizePt: 14,
      gridlines: true,
      valueAxis: false,
      gapPct: 40,
      overlapPct: 0,
    })
    expect(el).not.toHaveProperty('lineWidthPt')
    expect(el).not.toHaveProperty('categoryAxis')
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const opened = await openPptx(bytes)
    const xml = opened.archive.readText('ppt/charts/chart1.xml')!
    expect(xml).toContain(
      '<c:numFmt formatCode="0&quot;%&quot;" sourceLinked="0"/><c:dLblPos val="inEnd"/>',
    )
    expect(xml).toContain('<c:gapWidth val="40"/>')
    expect(xml).toContain(
      '<c:majorGridlines/><c:numFmt formatCode="0&quot;%&quot;" sourceLinked="0"/>',
    )
    expect(xml).toContain('<a:defRPr sz="1400">')
    expect(xml.match(/<c:delete val="1"\/>/g)).toHaveLength(1)
    const model = (opened.deck.slides[0]!.elements[1] as ChartElement).chart
    expect(model.valAxis).toMatchObject({ numFmt: '0"%"' })
  })

  it('a line chart takes its stroke and marker size, and values out of range are brought in', async () => {
    const r = parse({
      chart: 'line',
      horizontal: false,
      lineWidthPt: 1,
      markerSizePt: 500,
      sizePt: 2,
      gapPct: 10,
      categoryAxis: false,
    })
    if (!r.ok) throw new Error(r.error)
    expect(r.spec.elements[1]).toMatchObject({
      lineWidthPt: 1,
      markerSizePt: 72,
      sizePt: 6,
      categoryAxis: false,
    })
    expect(r.spec.elements[1]).not.toHaveProperty('gapPct')
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const xml = (await openPptx(bytes)).archive.readText('ppt/charts/chart1.xml')!
    expect(xml).toContain('<a:ln w="12700">')
    expect(xml).toContain('<c:size val="72"/>')
  })
})

describe('page spec text size', () => {
  it('sets display type above 160pt, and says so when a size is past what a page takes', () => {
    const big = parsePageSpec(
      JSON.stringify({
        elements: [textSpec('+73%', { paragraphs: [{ runs: [{ text: '+73%', sizePt: 190 }] }] })],
      }),
    )
    const huge = parsePageSpec(
      JSON.stringify({
        elements: [textSpec('+73%', { paragraphs: [{ runs: [{ text: '+73%', sizePt: 900 }] }] })],
      }),
    )
    if (!big.ok || !huge.ok) throw new Error('parse failed')
    const size = (r: typeof big) =>
      (r.spec.elements[0] as { paragraphs: { runs: { sizePt?: number }[] }[] }).paragraphs[0]!
        .runs[0]!.sizePt
    expect(size(big)).toBe(190)
    expect(big.warnings).toEqual([])
    expect(size(huge)).toBe(400)
    expect(huge.warnings).toEqual(['text of 900pt is set at 400pt, the largest a page takes'])
  })
})

describe('page spec pie colors', () => {
  it('colors the slices of a pie, not the whole series', async () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          {
            type: 'chart',
            chart: 'pie',
            x: 0,
            y: 0,
            w: 400,
            h: 400,
            categories: ['A', 'B', 'C'],
            series: [{ name: 'Share', values: [50, 30, 20] }],
            colors: ['#111111', '#222222'],
          },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const xml = (await openPptx(bytes)).archive.readText('ppt/charts/chart1.xml')!
    expect(
      [...xml.matchAll(/<c:dPt><c:idx val="(\d)"\/>.*?srgbClr val="(\w+)"/g)].map((m) =>
        m.slice(1),
      ),
    ).toEqual([
      ['0', '111111'],
      ['1', '222222'],
      ['2', '111111'],
    ])
  })
})

describe('page spec shape styling', () => {
  const build = async (shape: Record<string, unknown>) => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [{ type: 'shape', shape: 'rect', x: 0, y: 0, w: 400, h: 200, ...shape }],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const el = (await openPptx(bytes)).deck.slides[0]!.elements[0] as TextElement
    return { spec: r.spec.elements[0]!, el, xml: el.anchor.originalXml }
  }

  it('fills a shape with a linear gradient and needs no solid fill beside it', async () => {
    const { el, xml } = await build({
      gradient: {
        angle: 90,
        stops: [
          { pos: 0, color: '#1F3A5F' },
          { pos: 100, color: '#0E1A2B80' },
        ],
      },
    })
    expect(el.fill).toMatchObject({ type: 'gradient', angle: 5400000 })
    expect(xml).toContain('<a:gs pos="0">')
    expect(xml).toContain('<a:gs pos="100000">')
  })

  it('drops a gradient with fewer than two usable stops', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          textSpec('Title'),
          {
            type: 'shape',
            shape: 'rect',
            x: 0,
            y: 0,
            w: 10,
            h: 10,
            gradient: { stops: [{ pos: 0, color: '#111111' }, { pos: 50 }] },
          },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    expect(r.spec.elements).toHaveLength(1)
  })

  it('writes dashed and dotted outlines', async () => {
    const dashed = await build({ stroke: { color: '#333333', widthPt: 1, dash: 'dash' } })
    const dotted = await build({ stroke: { color: '#333333', widthPt: 1, dash: 'dot' } })
    const solid = await build({ stroke: { color: '#333333', widthPt: 1, dash: 'wavy' } })
    expect(dashed.xml).toContain('<a:prstDash val="dash"/>')
    expect(dotted.xml).toContain('<a:prstDash val="sysDot"/>')
    expect(solid.xml).not.toContain('prstDash')
  })

  it('turns a CSS-style shadow into an outer shadow (offset to distance and direction)', async () => {
    const { xml } = await build({
      fill: '#FFFFFF',
      shadow: { color: '#00000033', x: 0, y: 4, blur: 12 },
    })
    expect(xml).toMatch(/<a:outerShdw [^>]*blurRad="114300"[^>]*dist="38100"[^>]*dir="5400000"/)
  })

  it('writes letter spacing on a run', async () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          {
            type: 'text',
            x: 0,
            y: 0,
            w: 400,
            h: 40,
            paragraphs: [{ runs: [{ text: 'PART 3', sizePt: 12, spacingPt: 1.5 }] }],
          },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const el = (await openPptx(bytes)).deck.slides[0]!.elements[0] as TextElement
    expect(el.text!.paragraphs[0]!.runs[0]!.letterSpacing).toBe(1.5)
  })
})

describe('page spec table rules', () => {
  it('rules only the top and bottom of every row when the border is horizontal', async () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          {
            type: 'table',
            x: 0,
            y: 0,
            w: 400,
            h: 80,
            border: { color: '#DDDDDD', widthPt: 1, sides: 'horizontal' },
            rows: [
              ['a', 'b'],
              ['c', 'd'],
            ],
          },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const xml = (await openPptx(bytes)).deck.slides[0]!.elements[0]!.anchor.originalXml
    expect(xml).toContain('<a:lnT ')
    expect(xml).toContain('<a:lnB ')
    expect(xml).not.toContain('<a:lnL ')
    expect(xml).not.toContain('<a:lnR ')
  })
})

describe('page spec table rules across a row merge', () => {
  it('rules a row-merged cell at its top and bottom only', async () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          {
            type: 'table',
            x: 0,
            y: 0,
            w: 400,
            h: 120,
            border: { color: '#DDDDDD', widthPt: 1, sides: 'horizontal' },
            rows: [[{ text: 'merged', rowSpan: 3 }, 'b'], ['d'], ['e']],
          },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const table = (await openPptx(bytes)).deck.slides[0]!.elements[0] as TableElement
    const cells = [...table.anchor.originalXml.matchAll(/<a:tc\b[^>]*>.*?<\/a:tc>/gs)].map(
      (m) => (m[0].includes('<a:lnT ') ? 'T' : '') + (m[0].includes('<a:lnB ') ? 'B' : ''),
    )
    // per row: the merged column, then the plain one. The merge's first cell keeps both
    // rules, the cell under it none, and the last covered cell the bottom rule.
    expect(cells).toEqual(['TB', 'TB', '', 'TB', 'B', 'TB'])
    // the renderer draws the merged box from its first cell, down to the table's last row
    expect(table.rows[0]![0]!.borders).toMatchObject({ t: {}, b: {} })
  })
})

describe('page spec element cap', () => {
  it('builds a page of 300 elements whole and stops only at 1000', () => {
    const many = (n: number) =>
      JSON.stringify({
        elements: Array.from({ length: n }, (_v, i) => ({
          type: 'shape',
          shape: 'rect',
          x: i,
          y: 0,
          w: 5,
          h: 5,
          fill: '#111111',
        })),
      })
    const dense = parsePageSpec(many(300))
    const over = parsePageSpec(many(1010))
    if (!dense.ok || !over.ok) throw new Error('parse failed')
    expect(dense.spec.elements).toHaveLength(300)
    expect(over.spec.elements).toHaveLength(1000)
    expect(over.warnings.join(' ')).toContain('element cap 1000')
  })
})

describe('parseLenientJson', () => {
  it('rejects a quote repair that merges two members', () => {
    expect(parseLenientJson('{"k0":"y"z",","k1":"„Minta", aalma"}').ok).toBe(false)
  })
  it('keeps a plain-quoted value intact after a low-9 quote closed in the previous member', () => {
    expect(parseLenientJson('{"a":"„x","b":"y "q" z"}')).toEqual({
      ok: true,
      value: { a: '„x', b: 'y "q" z' },
    })
  })
})

describe('page spec bleed and table padding', () => {
  const parse = (elements: unknown[]) => {
    const r = parsePageSpec(JSON.stringify({ elements }))
    if (!r.ok) throw new Error(r.error)
    return r
  }

  it('keeps a textless shape and a picture that run past the canvas, and builds them there', async () => {
    const r = parse([
      { type: 'shape', shape: 'ellipse', x: 900, y: -200, w: 600, h: 600, fill: '#D9CCF2' },
      { type: 'image', url: 'https://example.com/a.png', x: -100, y: 400, w: 500, h: 500 },
    ])
    expect(r.spec.elements[0]).toMatchObject({ x: 900, y: -200, w: 600, h: 600 })
    expect(r.spec.elements[1]).toMatchObject({ x: -100, y: 400, w: 500, h: 500 })
    const { bytes } = await buildPagePptx(r.spec, {
      fetchImage: async () => ({ bytes: PNG_1PX, ext: 'png' }),
    })
    const [circle, photo] = (await openPptx(bytes)).deck.slides[0]!.elements
    expect(circle!.transform.offset).toEqual({
      x: 900 * 9525,
      y: -200 * 9525,
      cx: 600 * 9525,
      cy: 600 * 9525,
    })
    expect(photo!.transform.offset).toMatchObject({ x: -100 * 9525, cx: 500 * 9525 })
  })

  it('still pulls text and a labelled shape back inside, and drops what lies fully outside', () => {
    const r = parse([
      textSpec('Title', { x: 1000, w: 600 }),
      {
        type: 'shape',
        shape: 'rect',
        x: -50,
        y: 0,
        w: 300,
        h: 100,
        fill: '#111111',
        paragraphs: [{ runs: [{ text: 'Label' }] }],
      },
      { type: 'shape', shape: 'rect', x: 1400, y: 0, w: 100, h: 100, fill: '#111111' },
    ])
    expect(r.spec.elements).toHaveLength(2)
    expect(r.spec.elements[0]).toMatchObject({ x: 1000, w: 280 })
    expect(r.spec.elements[1]).toMatchObject({ x: 0, w: 250 })
  })

  it('writes the table padding as cell margins', async () => {
    const r = parse([
      {
        type: 'table',
        x: 80,
        y: 80,
        w: 600,
        h: 120,
        padding: [6, 2],
        rows: [
          ['A', 'B'],
          ['1', '2'],
        ],
      },
    ])
    expect(r.spec.elements[0]).toMatchObject({ padding: { x: 6, y: 2 } })
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const xml = (await openPptx(bytes)).deck.slides[0]!.elements[0]!.anchor.originalXml
    expect(xml).toContain('marL="57150"')
    expect(xml).toContain('marT="19050"')
  })
})

describe('page spec borderless table', () => {
  it('writes every cell edge as no line, so no default rule is drawn', async () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          {
            type: 'table',
            x: 80,
            y: 80,
            w: 400,
            h: 80,
            rows: [
              ['A', 'B'],
              ['1', '2'],
            ],
          },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    const { bytes } = await buildPagePptx(r.spec, { fetchImage: async () => null })
    const opened = await openPptx(bytes)
    const xml = opened.deck.slides[0]!.elements[0]!.anchor.originalXml
    expect(xml.match(/<a:lnL w="0"><a:noFill\/><\/a:lnL>/g)).toHaveLength(4)
    const [table] = buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, {
      fitWidthPx: 1280,
      metrics: new HeuristicMetrics(),
    }).nodes
    expect(JSON.stringify(table)).not.toMatch(/"borders":\{[^}]*"color"/)
  })
})

describe('page spec image focus', () => {
  it('keeps the focused part of the picture in the cover crop', async () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          {
            type: 'image',
            url: 'https://example.com/a.png',
            x: 0,
            y: 0,
            w: 400,
            h: 400,
            focus: [0, 0.5],
          },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    expect(r.spec.elements[0]).toMatchObject({ focus: { x: 0, y: 0.5 } })
    const { bytes } = await buildPagePptx(r.spec, {
      fetchImage: async () => ({ bytes: PNG_1PX, ext: 'png' }),
      imageDims: () => ({ width: 2000, height: 1000 }),
    })
    const pic = (await openPptx(bytes)).deck.slides[0]!.elements[0] as PictureElement
    expect(pic.srcRect!.l).toBeCloseTo(0)
    expect(pic.srcRect!.r).toBeCloseTo(0.5)
  })

  it('names the sides a focused crop really cuts off', async () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          {
            type: 'image',
            url: 'https://example.com/a.png',
            x: 0,
            y: 0,
            w: 800,
            h: 100,
            focus: [0.5, 0],
          },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    const { imageWarnings } = await buildPagePptx(r.spec, {
      fetchImage: async () => ({ bytes: PNG_1PX, ext: 'png' }),
      imageDims: () => ({ width: 1000, height: 1000 }),
    })
    expect(imageWarnings[0]).toContain('cover crop, bottom cut off')
  })
})

describe('page spec extended looks', () => {
  const build = async (element: Record<string, unknown>) => {
    const r = parsePageSpec(
      JSON.stringify({ elements: [{ x: 100, y: 100, w: 400, h: 200, ...element }] }),
    )
    if (!r.ok) throw new Error(r.error)
    const built = await buildPagePptx(r.spec, {
      fetchImage: async () => ({ bytes: PNG_1PX, ext: 'png' }),
    })
    const el = (await openPptx(built.bytes)).deck.slides[0]!.elements[0]!
    return { el, xml: el.anchor.originalXml, warnings: r.warnings }
  }
  const text = (run: Record<string, unknown>, paragraph: Record<string, unknown> = {}) => ({
    type: 'text',
    paragraphs: [{ ...paragraph, runs: [{ text: 'Sample', sizePt: 14, ...run }] }],
  })

  it('rotates a shape, a text box and a picture around their centers', async () => {
    const shape = await build({ type: 'shape', shape: 'rect', fill: '#112233', rot: 45 })
    const box = await build({ ...text({}), rot: -90 })
    const pic = await build({ type: 'image', url: 'https://example.com/a.png', rot: 10 })
    expect(shape.el.transform.rot).toBe(45 * 60000)
    expect(box.el.transform.rot).toBe(270 * 60000)
    expect(pic.el.transform.rot).toBe(10 * 60000)
  })

  it('crops a picture to an ellipse or to rounded corners, fades it and gives it a shadow', async () => {
    const round = await build({ type: 'image', url: 'https://example.com/a.png', mask: 'ellipse' })
    const soft = await build({
      type: 'image',
      url: 'https://example.com/a.png',
      radius: 20,
      opacity: 0.4,
      shadow: { color: '#00000040', x: 0, y: 8, blur: 24 },
    })
    expect((round.el as PictureElement).presetGeometry).toBe('ellipse')
    const pic = soft.el as PictureElement
    expect(pic.presetGeometry).toBe('roundRect')
    expect(pic.adjust).toEqual({ adj: 10000 })
    expect(pic.opacity).toBeCloseTo(0.4)
    expect(pic.shadow).toBeTruthy()
  })

  it('fills a shape with a radial gradient', async () => {
    const { el, xml } = await build({
      type: 'shape',
      shape: 'ellipse',
      gradient: {
        radial: true,
        stops: [
          { pos: 0, color: '#FFFFFF' },
          { pos: 100, color: '#1F3A5F' },
        ],
      },
    })
    expect((el as TextElement).fill).toMatchObject({ type: 'gradient', path: 'circle' })
    expect(xml).toContain('<a:path path="circle">')
  })

  it('draws an inset shadow and a glow', async () => {
    const { xml } = await build({
      type: 'shape',
      shape: 'roundRect',
      fill: '#FFFFFF',
      shadow: { color: '#00000033', x: 0, y: 2, blur: 6, inset: true },
      glow: { color: '#4FD1C580', radius: 12 },
    })
    expect(xml).toContain('<a:innerShdw')
    expect(xml).toMatch(/<a:glow rad="114300"/)
  })

  it('writes underline, strikethrough, superscript, highlight and a link on a run', async () => {
    const { el, xml } = await build(
      text({
        underline: true,
        strike: true,
        baseline: 'super',
        highlight: '#FFEE00',
        link: 'https://example.com/report',
      }),
    )
    const run = (el as TextElement).text!.paragraphs[0]!.runs[0]!
    expect(run).toMatchObject({ underline: true, strike: true, baseline: 30, highlight: '#FFEE00' })
    expect(run.hyperlink).toBe('https://example.com/report')
    expect(xml).toMatch(/<a:hlinkClick [^>]*r:id="rId\d+"/)
  })

  it('ignores a link that is not http(s)', async () => {
    const { el } = await build(text({ link: 'javascript:alert(1)' }))
    expect((el as TextElement).text!.paragraphs[0]!.runs[0]!.hyperlink).toBeUndefined()
  })

  it('numbers a list and indents a nested level', async () => {
    const { el } = await build(text({}, { bullet: 'number', level: 1 }))
    const p = (el as TextElement).text!.paragraphs[0]!
    expect(p.bullet).toMatchObject({ type: 'number' })
    expect(p.level).toBe(1)
    expect(p.marL).toBe(457200)
  })

  it('sets a text box vertically and leaves its height alone', async () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          {
            ...text({ text: 'Vertical heading text' }),
            x: 40,
            y: 40,
            w: 60,
            h: 500,
            vertical: true,
          },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    const { bytes } = await buildPagePptx(r.spec, {
      fetchImage: async () => null,
      fontMetrics: new HeuristicMetrics(),
    })
    const el = (await openPptx(bytes)).deck.slides[0]!.elements[0] as TextElement
    expect(el.text!.vert).toBe('eaVert')
    expect(el.transform.offset.cy).toBe(500 * 9525)
  })

  it('accepts any preset geometry and a double-headed line', async () => {
    const callout = await build({ type: 'shape', shape: 'wedgeRoundRectCallout', fill: '#EEEEEE' })
    const line = await build({
      type: 'shape',
      shape: 'lineArrowDouble',
      stroke: { color: '#333333', widthPt: 1.5 },
    })
    const unknown = await build({ type: 'shape', shape: 'blob', fill: '#EEEEEE' })
    expect((callout.el as TextElement).presetGeometry).toBe('wedgeRoundRectCallout')
    expect((line.el as TextElement).stroke).toMatchObject({
      headEnd: { type: 'triangle' },
      tailEnd: { type: 'triangle' },
    })
    expect((unknown.el as TextElement).presetGeometry).toBe('rect')
    expect(unknown.warnings.join()).toContain('unknown shape "blob"')
  })

  it('builds an SVG path as a custom geometry stretched from its viewBox', async () => {
    const { el, xml } = await build({
      type: 'shape',
      shape: 'path',
      path: 'M12 2 L22 22 H2 Z',
      viewBox: [24, 24],
      w: 48,
      h: 48,
      stroke: { color: '#1F3A5F', widthPt: 2 },
    })
    expect((el as TextElement).customGeometry).toBeTruthy()
    expect(xml).toContain('<a:path w="24000" h="24000">')
    expect(xml).toContain('<a:moveTo><a:pt x="12000" y="2000"/></a:moveTo>')
    expect(xml).toContain('<a:lnTo><a:pt x="2000" y="22000"/></a:lnTo>')
    expect(xml).toContain('<a:close/>')
    expect(xml).toContain('<a:round/>')
    expect(xml).toMatch(/<\/a:custGeom><a:noFill\/>/)
  })

  it('resolves relative commands, smooth curves and arcs of a minified icon path', async () => {
    const { xml } = await build({
      type: 'shape',
      shape: 'path',
      path: 'M2 12a10 10 0 1020 0 10 10 0 10-20 0zm6-2c1-2 3-2 4 0s3 2 4 0',
      viewBox: [0, 0, 24, 24],
      fill: '#1F3A5F',
    })
    expect(xml.match(/<a:cubicBezTo>/g)!.length).toBeGreaterThanOrEqual(6)
    expect(xml).toContain('<a:pt x="22000" y="12000"/>')
    expect(xml).not.toMatch(/x="-|y="-|NaN/)
  })

  it('renders what it wrote: the path outline, the picture crop and fade, the radial fill, the vertical text', async () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          {
            type: 'shape',
            shape: 'path',
            path: 'M12 2 L22 22 H2 Z',
            viewBox: [24, 24],
            x: 100,
            y: 100,
            w: 48,
            h: 48,
            stroke: { color: '#1F3A5F', widthPt: 2 },
            rot: 30,
          },
          {
            type: 'image',
            url: 'https://example.com/a.png',
            x: 300,
            y: 100,
            w: 100,
            h: 100,
            mask: 'ellipse',
            opacity: 0.5,
          },
          {
            type: 'shape',
            shape: 'ellipse',
            x: 500,
            y: 100,
            w: 100,
            h: 100,
            gradient: {
              radial: true,
              stops: [
                { pos: 0, color: '#FFFFFF' },
                { pos: 100, color: '#000000' },
              ],
            },
          },
          { ...text({}), x: 700, y: 100, w: 40, h: 300, vertical: true },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    const { bytes } = await buildPagePptx(r.spec, {
      fetchImage: async () => ({ bytes: PNG_1PX, ext: 'png' }),
    })
    const opened = await openPptx(bytes)
    const [icon, photo, disc, column] = buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, {
      fitWidthPx: 1280,
      metrics: new HeuristicMetrics(),
    }).nodes
    expect(icon).toMatchObject({
      pathData: 'M 24 4 L 44 44 L 4 44 Z',
      box: { rotationDeg: 30 },
      stroke: { cap: 'round', join: 'round' },
    })
    expect(photo).toMatchObject({
      opacity: 0.5,
      clip: { pathData: expect.stringContaining('A 50 50') },
    })
    expect(disc).toMatchObject({ fill: { kind: 'gradient', radial: true } })
    expect(column).toMatchObject({ text: { vert: 'eaVert' } })
  })

  it('drops a path shape whose data does not parse', () => {
    const r = parsePageSpec(
      JSON.stringify({
        elements: [
          textSpec('Title'),
          {
            type: 'shape',
            shape: 'path',
            path: 'L 0 0 nonsense',
            x: 0,
            y: 0,
            w: 10,
            h: 10,
            fill: '#111111',
          },
        ],
      }),
    )
    if (!r.ok) throw new Error(r.error)
    expect(r.spec.elements).toHaveLength(1)
    expect(r.warnings.join()).toContain('without usable path data')
  })
})
