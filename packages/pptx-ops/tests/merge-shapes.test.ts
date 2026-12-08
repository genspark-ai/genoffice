import { describe, it, expect } from 'vitest'
import {
  addElement,
  addPicture,
  createBlankPptx,
  elementDurableId,
  elementSpid,
  openPptx,
  savePptx,
  type GroupElement,
  type OpenedPptx,
  type PictureElement,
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
    const far = addElement(slide, { kind: 'rect', offset: { x: 8 * M, y: 0, cx: M, cy: M } })
    const before = state(opened)
    const cases: Array<[unknown, unknown, RegExp]> = [
      [[a.id, line.id], 'union', /line or connector/],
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

  const picture = (opened: OpenedPptx, offset: { x: number; y: number; cx: number; cy: number }) =>
    addPicture(opened, opened.deck.slides[0]!, {
      bytes: new Uint8Array(Buffer.from(PNG_B64, 'base64')),
      ext: 'png',
      offset,
      descr: 'A dot',
    })!

  it('a picture that comes first stays a picture, clipped to the result with its image in place', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const pic = picture(opened, { x: 0, y: 0, cx: 4 * M, cy: 2 * M })
    const rect = addElement(slide, { kind: 'rect', offset: { x: M, y: M, cx: M, cy: 3 * M } })
    const r = merge(opened, [pic.id, rect.id], 'intersect')
    expect(r.failures ?? []).toEqual([])
    expect(slide.elements.map((e) => e.id)).toEqual([pic.id])
    const merged = slide.elements[0] as PictureElement
    expect(merged.type).toBe('picture')
    expect(merged.transform.offset).toEqual({ x: M, y: M, cx: M, cy: M })
    expect(merged.srcRect).toEqual({ l: 0.25, t: 0.5, r: 0.5, b: 0 })
    expect(merged.customGeometry?.path).toBeTruthy()

    const reopened = await openPptx(await savePptx(opened))
    const xml = reopened.archive.readText(reopened.deck.slides[0]!.path)!
    expect(xml).toMatch(/<p:pic>[\s\S]*<a:srcRect l="25000" t="50000" r="50000"\/>/)
    expect(xml).toMatch(/<p:pic>[\s\S]*<a:custGeom>[\s\S]*<\/p:pic>/)
    expect(xml).toContain('descr="A dot"')
    expect(xml).not.toContain('<p:sp>')
  })

  it('a picture past its own frame is cropped by a negative amount', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const pic = picture(opened, { x: M, y: M, cx: 2 * M, cy: 2 * M })
    const rect = addElement(slide, { kind: 'rect', offset: { x: 0, y: M, cx: 2 * M, cy: 2 * M } })
    expect(merge(opened, [pic.id, rect.id], 'union').applied).toBe(true)
    const merged = slide.elements[0] as PictureElement
    expect(merged.transform.offset).toEqual({ x: 0, y: M, cx: 3 * M, cy: 2 * M })
    expect(merged.srcRect).toEqual({ l: -0.5, t: 0, r: 0, b: 0 })
  })

  it('a turned and mirrored picture keeps its turn, with the outline in its own frame', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const pic = picture(opened, { x: M, y: M, cx: 4 * M, cy: 2 * M })
    pic.transform = { ...pic.transform, rot: 90 * 60000, flipH: true }
    pic.dirtyTransform = true
    // on the slide the picture covers x 2M..4M, y 0..4M; keep its top half
    const rect = addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: 6 * M, cy: 2 * M } })
    expect(merge(opened, [pic.id, rect.id], 'intersect').applied).toBe(true)
    const merged = slide.elements[0] as PictureElement
    expect(merged.transform).toMatchObject({ rot: 90 * 60000, flipH: true, flipV: false })
    // unturned, that half is 2M wide and 2M tall, centred on (3M, 1M) of the slide
    expect(merged.transform.offset).toEqual({ x: 2 * M, y: 0, cx: 2 * M, cy: 2 * M })
    // the slide's top is the turned frame's left edge, which the flip makes the image's right half
    expect(merged.srcRect).toEqual({ l: 0.5, t: 0, r: 0, b: 0 })
  })

  it('a picture further down the list gives its frame and is removed', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const rect = addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: 2 * M, cy: 2 * M } })
    const pic = picture(opened, { x: M, y: M, cx: 2 * M, cy: 2 * M })
    expect(merge(opened, [rect.id, pic.id], 'subtract').applied).toBe(true)
    expect(slide.elements.map((e) => e.id)).toEqual([rect.id])
    const merged = slide.elements[0] as TextElement
    expect(merged.type).toBe('shape')
    expect(merged.customGeometry?.path).toBeTruthy()
    const reopened = await openPptx(await savePptx(opened))
    expect(reopened.archive.readText(reopened.deck.slides[0]!.path)!).not.toContain('<p:pic>')
    expect([...reopened.archive.entries.keys()].some((k) => k.startsWith('ppt/media/'))).toBe(false)
  })

  it('fragment with a picture first yields picture pieces', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const pic = picture(opened, { x: 0, y: 0, cx: 2 * M, cy: 2 * M })
    const rect = addElement(slide, { kind: 'rect', offset: { x: M, y: 0, cx: 2 * M, cy: 2 * M } })
    const r = merge(opened, [pic.id, rect.id], 'fragment')
    expect(r.failures ?? []).toEqual([])
    expect(slide.elements).toHaveLength(3)
    expect(slide.elements.every((e) => e.type === 'picture')).toBe(true)
    const crops = (slide.elements as PictureElement[]).map((e) => e.srcRect)
    expect(crops).toContainEqual({ l: 0, t: 0, r: 0.5, b: 0 })
    expect(crops).toContainEqual({ l: 0.5, t: 0, r: 0, b: 0 })
    expect(crops).toContainEqual({ l: 1, t: 0, r: -0.5, b: 0 })
    const reopened = await openPptx(await savePptx(opened))
    const xml = reopened.archive.readText(reopened.deck.slides[0]!.path)!
    expect(xml.match(/<p:pic>/g)).toHaveLength(3)
    const ids = xml.match(/<p:cNvPr id="\d+"/g)!
    expect(new Set(ids).size).toBe(ids.length)
  })

  it('a piece that lies wholly past the image is saved with the crop the session shows', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const pic = picture(opened, { x: 0, y: 0, cx: M / 10, cy: M / 10 })
    const rect = addElement(slide, { kind: 'rect', offset: { x: 4 * M, y: 0, cx: M, cy: M / 10 } })
    expect(merge(opened, [pic.id, rect.id], 'fragment').applied).toBe(true)
    const shown = (slide.elements as PictureElement[]).map((e) => [e.transform.offset, e.srcRect])
    expect(shown).toContainEqual([
      { x: 4 * M, y: 0, cx: M, cy: M / 10 },
      { l: 40, t: 0, r: -49, b: 0 },
    ])
    const reopened = await openPptx(await savePptx(opened))
    const saved = (reopened.deck.slides[0]!.elements as PictureElement[]).map((e) => [
      e.transform.offset,
      e.srcRect,
    ])
    expect(saved).toEqual(shown)
  })

  it('refuses a piece too far from the picture for a crop to hold, and changes nothing', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const pic = picture(opened, { x: 0, y: 0, cx: 100, cy: 100 })
    const rect = addElement(slide, { kind: 'rect', offset: { x: 4 * M, y: 0, cx: M, cy: M } })
    const before = state(opened)
    const r = merge(opened, [pic.id, rect.id], 'union')
    expect(r.applied).toBe(false)
    expect(r.failures![0]!.error).toMatch(/too far from the picture/)
    expect(state(opened)).toBe(before)
  })

  async function grouped() {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const { a, b } = twoRects(opened)
    const c = addElement(slide, { kind: 'rect', offset: { x: 5 * M, y: 0, cx: M, cy: M } })
    addElement(slide, { kind: 'rect', offset: { x: 0, y: 5 * M, cx: M, cy: M } })
    const r = runTxn(opened, {
      ops: [{ op: 'groupElements', target: { slide: 0 }, els: [a.id, b.id, c.id] }],
    })
    expect(r.applied).toBe(true)
    const group = () =>
      opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
    return { opened, group, outside: opened.deck.slides[0]!.elements[0]!.id }
  }

  const mergeIn = (opened: OpenedPptx, group: string, ids: string[], mode: string) =>
    runTxn(opened, { ops: [{ op: 'mergeShapes', target: { slide: 0 }, group, ids, mode }] })

  it('refuses the members of a group, as PowerPoint greys the command, and leaves the slide unchanged', async () => {
    const { opened, group, outside } = await grouped()
    const [a, b] = group().children
    const before = state(opened)
    for (const ids of [
      [a!.id, b!.id],
      [a!.id, outside],
    ]) {
      const r = mergeIn(opened, group().id, ids, 'union')
      expect(r.applied).toBe(false)
      expect(r.failures![0]!.error).toMatch(/members of a group are not merged/)
    }
    const top = merge(opened, [outside, a!.id], 'union')
    expect(top.applied).toBe(false)
    expect(top.failures![0]!.error).toMatch(/no element/)
    const whole = merge(opened, [outside, group().id], 'union')
    expect(whole.applied).toBe(false)
    expect(whole.failures![0]!.error).toMatch(/is a group/)
    expect(state(opened)).toBe(before)
  })
})
