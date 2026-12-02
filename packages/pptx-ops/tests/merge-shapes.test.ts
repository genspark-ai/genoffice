import { describe, it, expect } from 'vitest'
import {
  addElement,
  addPicture,
  createBlankPptx,
  elementDurableId,
  elementSpid,
  openPptx,
  savePptx,
  type OpenedPptx,
  type TextElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const M = 1_000_000
const PNG_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

async function deck(): Promise<OpenedPptx> {
  return openPptx(await createBlankPptx())
}

const els = (opened: OpenedPptx) => opened.deck.slides[0]!.elements as TextElement[]
const state = (opened: OpenedPptx) =>
  JSON.stringify(els(opened).map((e) => [e.id, e.transform, e.anchor.originalXml]))

function twoRects(opened: OpenedPptx) {
  const slide = opened.deck.slides[0]!
  const a = addElement(slide, {
    kind: 'rect',
    offset: { x: 0, y: 0, cx: 2 * M, cy: 2 * M },
    fillColor: '#FF0000',
    paragraphs: [{ runs: [{ text: 'First' }] }],
  })
  const b = addElement(slide, {
    kind: 'rect',
    offset: { x: M, y: M, cx: 2 * M, cy: 2 * M },
    fillColor: '#0000FF',
    paragraphs: [{ runs: [{ text: 'Second' }] }],
  })
  return { a, b }
}

const merge = (opened: OpenedPptx, ids: unknown, mode: unknown) =>
  runTxn(opened, { ops: [{ op: 'mergeShapes', target: { slide: 0 }, ids, mode }] })

describe('mergeShapes', () => {
  it('union turns the first shape into the result and removes the others', async () => {
    const opened = await deck()
    const { a, b } = twoRects(opened)
    const fill = structuredClone(a.fill)
    const r = merge(opened, [a.id, b.id], 'union')
    expect(r.failures ?? []).toEqual([])
    expect(r.applied).toBe(true)
    const after = els(opened)
    expect(after.map((e) => e.id)).toEqual([a.id])
    const merged = after[0]!
    expect(merged.transform).toMatchObject({
      offset: { x: 0, y: 0, cx: 3 * M, cy: 3 * M },
      rot: 0,
      flipH: false,
      flipV: false,
    })
    expect(merged.fill).toEqual(fill)
    expect(merged.presetGeometry).toBeUndefined()
    expect(merged.customGeometry?.path).toBeTruthy()
    expect(merged.text?.paragraphs[0]?.runs[0]?.text).toBe('First')
    expect(r.records![0]!.before).toEqual({ removed: [b.id] })

    const reopened = await openPptx(await savePptx(opened))
    const slide = reopened.deck.slides[0]!
    const xml = reopened.archive.readText(slide.path)!
    expect(xml.match(/<a:custGeom>/g)).toHaveLength(1)
    expect(xml).toContain('FF0000')
    expect(xml).not.toContain('0000FF')
    expect(xml).not.toContain('Second')
    const again = slide.elements[0] as TextElement
    expect(slide.elements).toHaveLength(1)
    expect(again.customGeometry).toEqual(merged.customGeometry)
    expect(again.transform.offset).toEqual(merged.transform.offset)
    expect(again.fill).toEqual(fill)
  })

  it('subtract writes the hole as a second sub-path', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const outer = addElement(slide, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: 3 * M, cy: 3 * M },
      fillColor: '#00AA00',
    })
    const inner = addElement(slide, { kind: 'ellipse', offset: { x: M, y: M, cx: M, cy: M } })
    outer.transform.rot = 90 * 60000
    expect(merge(opened, [outer.id, inner.id], 'subtract').applied).toBe(true)
    const merged = els(opened)[0]!
    expect(els(opened)).toHaveLength(1)
    expect(merged.transform.rot).toBe(0)
    expect(merged.transform.offset).toEqual({ x: 0, y: 0, cx: 3 * M, cy: 3 * M })
    expect(merged.customGeometry!.path!.match(/M/g)).toHaveLength(2)
    expect(merged.anchor.originalXml.match(/<a:moveTo>/g)).toHaveLength(2)
    expect(merged.anchor.originalXml.match(/<a:path /g)).toHaveLength(1)
    expect(merged.anchor.originalXml).not.toContain('rot=')
  })

  it('fragment makes one shape per region, copies directly above the first', async () => {
    const opened = await deck()
    const { a, b } = twoRects(opened)
    const top = addElement(opened.deck.slides[0]!, {
      kind: 'rect',
      offset: { x: 5 * M, y: 0, cx: M, cy: M },
    })
    const r = merge(opened, [a.id, b.id], 'fragment')
    expect(r.failures ?? []).toEqual([])
    const created = r.records![0]!.created!
    expect(created).toHaveLength(2)
    const after = els(opened)
    expect(after.map((e) => e.id)).toEqual([a.id, ...created, top.id])
    const pieces = after.slice(0, 3)
    for (const p of pieces) {
      expect(p.fill).toEqual(a.fill)
      expect(p.customGeometry?.path).toBeTruthy()
      expect(p.anchor.originalXml).toContain('FF0000')
    }
    expect(pieces[0]!.text?.paragraphs[0]?.runs[0]?.text).toBe('First')
    for (const copy of pieces.slice(1)) {
      expect(copy.text?.paragraphs).toEqual([{ runs: [{ text: '' }] }])
      expect(copy.anchor.originalXml).not.toContain('First')
    }
    expect(new Set(after.map(elementSpid)).size).toBe(4)
    expect(new Set(after.map(elementDurableId)).size).toBe(4)
    expect(pieces.map((p) => p.transform.offset)).toEqual([
      { x: 0, y: 0, cx: 2 * M, cy: 2 * M },
      { x: M, y: M, cx: M, cy: M },
      { x: M, y: M, cx: 2 * M, cy: 2 * M },
    ])

    const reopened = await openPptx(await savePptx(opened))
    const slide = reopened.deck.slides[0]!
    expect(reopened.archive.readText(slide.path)!.match(/<a:custGeom>/g)).toHaveLength(3)
    const shapes = slide.elements as TextElement[]
    expect(shapes).toHaveLength(4)
    expect(shapes.slice(0, 3).map((s) => s.customGeometry)).toEqual(
      pieces.map((p) => p.customGeometry),
    )
    expect(shapes.slice(0, 3).map((s) => s.transform.offset)).toEqual(
      pieces.map((p) => p.transform.offset),
    )
  })

  it('combine and intersect keep a single shape', async () => {
    for (const [mode, box] of [
      ['combine', { x: 0, y: 0, cx: 3 * M, cy: 3 * M }],
      ['intersect', { x: M, y: M, cx: M, cy: M }],
    ] as const) {
      const opened = await deck()
      const { a, b } = twoRects(opened)
      expect(merge(opened, [a.id, b.id], mode).applied).toBe(true)
      expect(els(opened)).toHaveLength(1)
      expect(els(opened)[0]!.transform.offset).toEqual(box)
    }
  })

  it('accepts durable ids', async () => {
    const opened = await deck()
    const { a, b } = twoRects(opened)
    const r = merge(opened, [elementDurableId(b), elementDurableId(a)], 'subtract')
    expect(r.applied).toBe(true)
    expect(els(opened).map((e) => e.id)).toEqual([b.id])
  })

  it('rejects sources without a closed outline and leaves the slide unchanged', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const { a, b } = twoRects(opened)
    const line = addElement(slide, {
      kind: 'lineArrow',
      offset: { x: 0, y: 0, cx: 3 * M, cy: 3 * M },
    })
    const pic = addPicture(opened, slide, {
      bytes: new Uint8Array(Buffer.from(PNG_B64, 'base64')),
      ext: 'png',
      offset: { x: 0, y: 0, cx: 2 * M, cy: 2 * M },
    })!
    const far = addElement(slide, { kind: 'rect', offset: { x: 8 * M, y: 0, cx: M, cy: M } })
    const before = state(opened)
    const cases: Array<[unknown, unknown, RegExp]> = [
      [[a.id, line.id], 'union', /line or connector/],
      [[a.id, pic.id], 'union', /is a picture/],
      [[a.id, far.id], 'intersect', /no common area/],
      [[far.id, a.id, b.id], 'intersect', /no common area/],
      [[a.id], 'union', /at least two/],
      [[a.id, a.id], 'union', /more than once/],
      [[a.id, 'nope'], 'union', /no element "nope"/],
      [[a.id, b.id], 'weld', /needs "mode"/],
    ]
    for (const [ids, mode, message] of cases) {
      const r = merge(opened, ids, mode)
      expect(r.applied).toBe(false)
      expect(r.failures![0]!.error).toMatch(message)
      expect(state(opened)).toBe(before)
    }
  })

  it('is rolled back with the rest of an atomic transaction', async () => {
    const opened = await deck()
    const { a, b } = twoRects(opened)
    const before = state(opened)
    const r = runTxn(opened, {
      ops: [
        { op: 'mergeShapes', target: { slide: 0 }, ids: [a.id, b.id], mode: 'fragment' },
        { op: 'reorderElement', target: { slide: 0, el: b.id }, dir: 'front' },
      ],
    })
    expect(r.applied).toBe(false)
    expect(state(opened)).toBe(before)
    expect(els(opened)[0]!.presetGeometry).toBe('rect')
  })
})
