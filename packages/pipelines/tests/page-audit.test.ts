import { describe, expect, it } from 'vitest'
import { HeuristicMetrics } from '@genoffice/pptx-render'
import { pageRepairIssues, reviewBuiltPage } from '../src/slides/page-audit'
import { buildPagePptx, parsePageSpec } from '../src/slides/page-spec'

const metrics = new HeuristicMetrics()
const LONG =
  'Freight margins fell for the third year running while fuel, wages and port fees all rose faster than the rates carriers could pass on to shippers'

const text = (value: string, box: Record<string, number>, sizePt = 18) => ({
  type: 'text',
  ...box,
  paragraphs: [{ runs: [{ text: value, sizePt, color: '#111111' }] }],
})
const card = (box: Record<string, number>) => ({
  type: 'shape',
  shape: 'roundRect',
  fill: '#EEEEEE',
  ...box,
})

async function review(elements: unknown[], images: Record<string, Uint8Array> = {}) {
  const parsed = parsePageSpec(JSON.stringify({ background: '#FFFFFF', elements }))
  if (!parsed.ok) throw new Error(parsed.error)
  const built = await buildPagePptx(parsed.spec, {
    fetchImage: async (url) => (images[url] ? { bytes: images[url]!, ext: 'png' } : null),
    fontMetrics: metrics,
  })
  const result = await reviewBuiltPage(built.bytes, parsed.spec, {
    metrics,
    names: parsed.names,
  })
  return { ...result, parsed, built }
}

describe('reviewBuiltPage', () => {
  it('finds nothing on a page whose boxes fit', async () => {
    const r = await review([
      card({ x: 80, y: 200, w: 400, h: 300 }),
      text('Fuel', { x: 100, y: 220, w: 360, h: 60 }),
      text('Wages', { x: 700, y: 220, w: 360, h: 60 }),
    ])
    expect(r.issues).toEqual([])
    expect(r.notes).toEqual([])
  })

  it('names two colliding text boxes by the numbers the author wrote', async () => {
    const r = await review([
      // dropped by the parser, so the kept elements are 1 and 2 in the author's array
      { type: 'shape', shape: 'rect', x: 0, y: 0, w: 10, h: 10 },
      text(LONG, { x: 100, y: 100, w: 300, h: 40 }),
      text('Second block', { x: 100, y: 150, w: 300, h: 40 }),
    ])
    expect(r.parsed.warnings.some((w) => w.startsWith('element 0:'))).toBe(true)
    expect(r.notes).toHaveLength(1)
    expect(r.notes[0]).toMatch(/^element 1: its text needs \d+px of height at 300px wide/)
    expect(r.issues).toHaveLength(1)
    expect(r.issues[0]).toMatch(/^Overlap: element 1".*" and element 2"Second block"/)
  })

  it('reports a text box that outgrew the card behind it', async () => {
    const r = await review([
      card({ x: 80, y: 80, w: 340, h: 90 }),
      text(LONG, { x: 100, y: 100, w: 300, h: 40 }),
    ])
    expect(r.issues).toHaveLength(1)
    expect(r.issues[0]).toMatch(/^Card overflow: element 1 runs \d+px past the bottom of element 0/)
  })

  it('leaves text set over a photo alone', async () => {
    const png = Uint8Array.from(
      atob(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
      ),
      (c) => c.charCodeAt(0),
    )
    const url = 'https://example.com/photo.png'
    const r = await review(
      [
        { type: 'image', url, x: 100, y: 100, w: 600, h: 400 },
        text('Caption over the photo', { x: 140, y: 380, w: 400, h: 60 }),
      ],
      { [url]: png },
    )
    expect(r.built.imageFailures).toEqual([])
    expect(r.issues).toEqual([])
  })
})

describe('pageRepairIssues', () => {
  it('keeps dropped elements, repeated text and the review findings', () => {
    const issues = pageRepairIssues(
      [
        'element 3: shape without fill or stroke, dropped',
        'element 4: unknown shape "blob", using rect',
        'elements 1 and 2: near-duplicate text ("Up 18%" / "Up 18% a year"); merge them or make one say something else',
      ],
      { issues: ['Overlap: element 1"A" and element 2"B" intersect by 10×10px'], notes: [] },
    )
    expect(issues).toHaveLength(3)
    expect(issues[0]).toContain('element 3')
    expect(issues[1]).toContain('near-duplicate text')
    expect(issues[2]).toContain('Overlap')
  })
})

describe('reviewBuiltPage element numbers', () => {
  it('skips a full-bleed shape that became the slide background', async () => {
    const r = await review([
      { type: 'shape', shape: 'rect', x: 0, y: 0, w: 1280, h: 720, fill: '#0E1A2B' },
      { type: 'shape', shape: 'rect', x: 0, y: 600, w: 1280, h: 120, fill: '#1F3A5F' },
      text(LONG, { x: 100, y: 100, w: 300, h: 40 }),
      text('Second block', { x: 100, y: 150, w: 300, h: 40 }),
    ])
    expect(r.issues).toHaveLength(1)
    expect(r.issues[0]).toMatch(/^Overlap: element 2".*" and element 3"Second block"/)
  })
})
