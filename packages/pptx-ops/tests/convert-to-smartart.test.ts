import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import {
  addElement,
  buildDgmDrawingXml,
  copyElementData,
  createBlankPptx,
  DGM_REL_TYPES,
  openPptx,
  pasteElements,
  savePptx,
  syncDiagramFrames,
  type GroupElement,
  type OpenedPptx,
  type Paragraph,
  type PassthroughElement,
  type TextElement,
} from '@genoffice/pptx-engine'
import {
  buildRenderSlide,
  type GroupRenderNode,
  type ShapeRenderNode,
} from '@genoffice/pptx-render'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const M = 1_000_000
const BOX = { x: M, y: 2 * M, cx: 6 * M, cy: 3 * M }

async function deck(): Promise<OpenedPptx> {
  return openPptx(await createBlankPptx())
}

const para = (text: string, level = 0): Paragraph => ({ runs: [{ text }], level })

function textBox(opened: OpenedPptx, paragraphs: Paragraph[], offset = BOX) {
  return addElement(opened.deck.slides[0]!, { kind: 'text', offset, paragraphs })
}

const convert = (opened: OpenedPptx, el: unknown, layout: unknown) =>
  runTxn(opened, { ops: [{ op: 'convertToSmartArt', target: { slide: 0, el }, layout }] })

const nodeTexts = (g: GroupElement) =>
  g.children
    .map((c) => (c as TextElement).text?.paragraphs.map((p) => p.runs.map((r) => r.text).join('')))
    .filter((t): t is string[] => !!t && t.some(Boolean))

describe('convertToSmartArt', () => {
  it('replaces the text box with a group at the same frame and z-order', async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    const below = addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: M, cy: M } })
    const src = textBox(opened, [para('Plan'), para(''), para('Do'), para('Check')])
    const above = addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: M, cy: M } })
    const before = opened.deck.slides[0]!.elements.length
    const r = convert(opened, src.id, 'process')
    expect(r.failures ?? []).toEqual([])
    expect(r.applied).toBe(true)

    const reopened = await openPptx(await savePptx(opened))
    const els = reopened.deck.slides[0]!.elements
    expect(els.length).toBe(before)
    const idx = els.findIndex((e) => e.type === 'group')
    const group = els[idx] as GroupElement
    expect(group.transform.offset).toEqual(BOX)
    expect(els[idx - 1]!.transform.offset).toEqual(below.transform.offset)
    expect(els[idx + 1]!.transform.offset).toEqual(above.transform.offset)
    expect(nodeTexts(group)).toEqual([['Plan'], ['Do'], ['Check']])
    expect(els.some((e) => e.id === src.id && e.type !== 'group')).toBe(false)
  })

  it('keeps every item past eight', async () => {
    const opened = await deck()
    const items = Array.from({ length: 11 }, (_, i) => `Item ${i + 1}`)
    for (const layout of ['list', 'process', 'cycle', 'pyramid', 'matrix', 'venn', 'hierarchy']) {
      const src = textBox(
        opened,
        items.map((t) => para(t)),
      )
      expect(convert(opened, src.id, layout).applied, layout).toBe(true)
      const group = opened.deck.slides[0]!.elements.at(-1) as GroupElement
      expect(nodeTexts(group).flat(), layout).toEqual(items)
      for (const c of group.children) {
        const o = c.transform.offset
        expect([layout, o.x >= -1 && o.x + o.cx <= BOX.cx + 20]).toEqual([layout, true])
        expect([layout, o.y >= -1 && o.y + o.cy <= BOX.cy + 20]).toEqual([layout, true])
      }
    }
  })

  it('a cycle past eight items keeps its nodes apart', async () => {
    const opened = await deck()
    const src = textBox(
      opened,
      Array.from({ length: 16 }, (_, i) => para(`Item ${i + 1}`)),
    )
    expect(convert(opened, src.id, 'cycle').applied).toBe(true)
    const boxes = (opened.deck.slides[0]!.elements.at(-1) as GroupElement).children.map(
      (c) => c.transform.offset,
    )
    boxes.forEach((a, i) => {
      const b = boxes[(i + 1) % boxes.length]!
      // two equal ellipses touch when their centres are one diameter apart, measured per axis
      const gap = Math.hypot((a.x - b.x) / a.cx, (a.y - b.y) / a.cy)
      expect([i, gap >= 1]).toEqual([i, true])
    })
  })

  it('addSmartArt rejects malformed nested items with a guided error', async () => {
    const opened = await deck()
    const add = (items: unknown) =>
      runTxn(opened, {
        ops: [{ op: 'addSmartArt', target: { slide: 0 }, layout: 'hierarchy', items, offset: BOX }],
      })
    for (const items of [
      [{ children: [] }],
      [{ text: 'A', children: 'B' }],
      [{ text: 'A', children: [7] }],
    ]) {
      const r = add(items)
      expect(r.applied).toBe(false)
      expect(JSON.stringify(r.failures)).toContain('each item is a string')
    }
    expect(add([{ text: 'A', children: [{ text: 'B' }] }, 'C']).applied).toBe(true)
  })

  it('hierarchy builds one row per indent level', async () => {
    const opened = await deck()
    const src = textBox(opened, [
      para('Root'),
      para('A', 1),
      para('A1', 2),
      para('A2', 2),
      para('B', 1),
    ])
    expect(convert(opened, src.id, 'hierarchy').applied).toBe(true)
    const group = opened.deck.slides[0]!.elements.at(-1) as GroupElement
    const rowOf = new Map<string, number>()
    for (const c of group.children) {
      const t = (c as TextElement).text?.paragraphs[0]?.runs[0]?.text
      if (t) rowOf.set(t, c.transform.offset.y)
    }
    expect([...rowOf.keys()].sort()).toEqual(['A', 'A1', 'A2', 'B', 'Root'])
    expect(rowOf.get('Root')!).toBeLessThan(rowOf.get('A')!)
    expect(rowOf.get('A')).toBe(rowOf.get('B'))
    expect(rowOf.get('A')!).toBeLessThan(rowOf.get('A1')!)
    expect(rowOf.get('A1')).toBe(rowOf.get('A2'))
  })

  it('other layouts keep nested paragraphs as bullets inside the node', async () => {
    const opened = await deck()
    const src = textBox(opened, [para('One'), para('a', 1), para('b', 2), para('Two')])
    expect(convert(opened, src.id, 'list').applied).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    const group = reopened.deck.slides[0]!.elements.at(-1) as GroupElement
    expect(nodeTexts(group)).toEqual([['One', 'a', 'b'], ['Two']])
    const first = (group.children[0] as TextElement).text!.paragraphs
    expect(first.map((p) => p.level ?? 0)).toEqual([0, 1, 2])
  })

  it('keeps soft line breaks and escapes markup', async () => {
    const opened = await deck()
    const src = textBox(opened, [{ runs: [{ text: 'A & <B>' }, { text: '\n' }, { text: 'C' }] }])
    expect(convert(opened, src.id, 'list').applied).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    const group = reopened.deck.slides[0]!.elements.at(-1) as GroupElement
    expect(nodeTexts(group)).toEqual([['A & <B>\nC']])
  })

  it('carries the rotation over', async () => {
    const opened = await deck()
    const src = textBox(opened, [para('One'), para('Two')])
    src.transform.rot = 30 * 60000
    src.dirtyTransform = true
    expect(convert(opened, src.id, 'cycle').applied).toBe(true)
    const group = opened.deck.slides[0]!.elements.at(-1) as GroupElement
    expect(group.transform.rot).toBe(30 * 60000)
  })

  it('rejects empty text, other element kinds and unknown layouts without changing anything', async () => {
    const opened = await deck()
    const empty = textBox(opened, [para(''), para('  ')])
    const full = textBox(opened, [para('One')])
    const state = () =>
      JSON.stringify(opened.deck.slides[0]!.elements.map((e) => [e.id, e.anchor.originalXml]))
    const before = state()
    expect(convert(opened, empty.id, 'list').applied).toBe(false)
    expect(convert(opened, full.id, 'spiral').applied).toBe(false)
    expect(convert(opened, 'nope', 'list').applied).toBe(false)
    expect(state()).toBe(before)
  })

  it('without "real" the ops produce what they always did: a group of shapes', async () => {
    const opened = await deck()
    const src = textBox(opened, [para('Plan'), para('Do')])
    expect(convert(opened, src.id, 'process').applied).toBe(true)
    const added = runTxn(opened, {
      ops: [
        {
          op: 'addSmartArt',
          target: { slide: 0 },
          layout: 'process',
          items: ['a', 'b'],
          offset: BOX,
        },
      ],
    })
    expect(added.applied).toBe(true)
    expect(opened.deck.slides[0]!.elements.map((e) => e.type)).toEqual(['group', 'group'])
    expect([...opened.archive.entries.keys()].some((p) => p.startsWith('ppt/diagrams/'))).toBe(
      false,
    )
  })
})

describe('"real": true asks for a real diagram', () => {
  const diagramParts = (opened: OpenedPptx) =>
    [...opened.archive.entries.keys()].filter((p) => p.startsWith('ppt/diagrams/')).sort()
  const frame = (opened: OpenedPptx) =>
    opened.deck.slides[0]!.elements.find((e) => e.type === 'passthrough') as PassthroughElement

  it("convertToSmartArt writes the diagram in the text box's frame and place", async () => {
    const opened = await deck()
    const slide = opened.deck.slides[0]!
    addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: M, cy: M } })
    const src = textBox(opened, [para('Plan'), para('Scope', 1), para('Do')])
    addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: M, cy: M } })
    const r = runTxn(opened, {
      ops: [
        {
          op: 'convertToSmartArt',
          target: { slide: 0, el: src.id },
          layout: 'process',
          real: true,
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const els = opened.deck.slides[0]!.elements
    expect(els.map((e) => e.type)).toEqual(['shape', 'passthrough', 'shape'])
    expect(r.records![0]!.created).toEqual([els[1]!.id])
    expect(els[1]!.transform.offset).toEqual(BOX)
    expect(frame(opened).diagram).toMatchObject({
      layout: 'basicProcess',
      items: [{ text: 'Plan', children: [{ text: 'Scope' }] }, { text: 'Do' }],
    })
    expect(diagramParts(opened)).toHaveLength(5)
    const again = await openPptx(await savePptx(opened))
    expect(frame(again).diagram?.items.map((i) => i.text)).toEqual(['Plan', 'Do'])
  })

  it.each([
    'verticalBlockList',
    'horizontalBulletList',
    'verticalChevronList',
    'chevronList',
    'continuousBlockProcess',
    'pyramidList',
    'basicTimeline',
    'targetList',
    'basicTarget',
    'hierarchyList',
    'radialList',
    'verticalPictureAccentList',
    'continuousPictureList',
    'bendingPictureAccentList',
  ])('"%s" is only ever a real diagram: both ops write one without "real"', async (layout) => {
    const opened = await deck()
    const src = textBox(opened, [para('Plan'), para('Scope', 1), para('Do')])
    const r = runTxn(opened, {
      ops: [
        { op: 'convertToSmartArt', target: { slide: 0, el: src.id }, layout },
        { op: 'addSmartArt', target: { slide: 0 }, layout, items: ['a', 'b'], offset: BOX },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const frames = opened.deck.slides[0]!.elements as PassthroughElement[]
    expect(frames.map((f) => f.diagram?.layout)).toEqual([layout, layout])
    expect(frames[0]!.diagram?.items).toEqual([
      { text: 'Plan', children: [{ text: 'Scope' }] },
      { text: 'Do' },
    ])
    expect(frames[0]!.transform.offset).toEqual(BOX)
    expect(diagramParts(opened)).toHaveLength(10)
    const again = await openPptx(await savePptx(opened))
    expect(
      (again.deck.slides[0]!.elements as PassthroughElement[]).map((f) => f.diagram?.layout),
    ).toEqual([layout, layout])
  })

  it('a layout neither op knows is refused by name', async () => {
    const opened = await deck()
    const r = runTxn(opened, {
      ops: [
        { op: 'addSmartArt', target: { slide: 0 }, layout: 'spiral', items: ['a'], offset: BOX },
      ],
    })
    expect(r.applied).toBe(false)
    expect(r.failures![0]!.error).toMatch(
      /needs "layout": list\/process\/.*\/bendingPictureAccentList/,
    )
  })

  it('a real "hierarchy" is an Organization Chart: plain texts are the first over the rest', async () => {
    const opened = await deck()
    const src = textBox(opened, [para('Chief'), para('Sales', 1), para('Ops', 1), para('Board')])
    const r = runTxn(opened, {
      ops: [
        {
          op: 'convertToSmartArt',
          target: { slide: 0, el: src.id },
          layout: 'hierarchy',
          real: true,
        },
        {
          op: 'addSmartArt',
          target: { slide: 0 },
          layout: 'hierarchy',
          items: ['Chief', 'Sales', 'Ops'],
          offset: BOX,
          real: true,
        },
        {
          op: 'addSmartArt',
          target: { slide: 0 },
          layout: 'hierarchy',
          items: [{ text: 'A' }, 'B'],
          offset: BOX,
          real: true,
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const frames = opened.deck.slides[0]!.elements as PassthroughElement[]
    expect(frames.map((f) => f.diagram?.layout)).toEqual(Array(3).fill('organizationChart'))
    // paragraphs keep their levels; every top-level paragraph is a box of the top row
    expect(frames[0]!.diagram?.items).toEqual([
      { text: 'Chief', children: [{ text: 'Sales' }, { text: 'Ops' }] },
      { text: 'Board' },
    ])
    expect(frames[1]!.diagram?.items).toEqual([
      { text: 'Chief', children: [{ text: 'Sales' }, { text: 'Ops' }] },
    ])
    expect(frames[2]!.diagram?.items).toEqual([{ text: 'A' }, { text: 'B' }])
  })

  it.each([
    ['list', 'verticalBulletList'],
    ['cycle', 'basicCycle'],
    ['matrix', 'basicMatrix'],
    ['venn', 'basicVenn'],
    ['pyramid', 'basicPyramid'],
  ])('"%s" is written as a %s, by both ops, and edited like one', async (layout, real) => {
    const opened = await deck()
    const src = textBox(opened, [para('Plan'), para('Scope', 1), para('Do')])
    const r = runTxn(opened, {
      ops: [{ op: 'convertToSmartArt', target: { slide: 0, el: src.id }, layout, real: true }],
    })
    expect(r.failures ?? []).toEqual([])
    expect(frame(opened).diagram).toMatchObject({
      layout: real,
      items: [{ text: 'Plan', children: [{ text: 'Scope' }] }, { text: 'Do' }],
    })
    expect(frame(opened).transform.offset).toEqual(BOX)
    const id = frame(opened).id
    const edited = runTxn(opened, {
      ops: [
        { op: 'setSmartArtItems', target: { slide: 0, el: id }, items: ['Plan', 'Do', 'Check'] },
        { op: 'setFill', target: { slide: 0, el: id }, fill: '#1F7A4D' },
      ],
    })
    expect(edited.failures ?? []).toEqual([])
    expect(frame(opened).diagram?.items).toEqual([
      { text: 'Plan' },
      { text: 'Do' },
      { text: 'Check' },
    ])
    expect(opened.archive.readText('ppt/diagrams/colors1.xml')).toContain('val="1F7A4D"')
    const added = runTxn(opened, {
      ops: [
        {
          op: 'addSmartArt',
          target: { slide: 0 },
          layout,
          items: ['a', 'b'],
          offset: BOX,
          real: true,
        },
      ],
    })
    expect(added.failures ?? []).toEqual([])
    expect(diagramParts(opened)).toHaveLength(10)
    // without the flag the same layout is still the group of shapes it was
    const group = runTxn(opened, {
      ops: [{ op: 'addSmartArt', target: { slide: 0 }, layout, items: ['a', 'b'], offset: BOX }],
    })
    expect(group.failures ?? []).toEqual([])
    expect(opened.deck.slides[0]!.elements.at(-1)!.type).toBe('group')
    const again = await openPptx(await savePptx(opened))
    expect(again.deck.slides[0]!.elements.map((e) => e.type)).toEqual([
      'passthrough',
      'passthrough',
      'group',
    ])
  })

  it('addSmartArt inserts one, and setSmartArtItems replaces its items', async () => {
    const opened = await deck()
    const added = runTxn(opened, {
      ops: [
        {
          op: 'addSmartArt',
          target: { slide: 0 },
          layout: 'process',
          items: ['a', 'b', 'c'],
          offset: BOX,
          real: true,
        },
      ],
    })
    expect(added.failures ?? []).toEqual([])
    const id = added.records![0]!.created![0]!
    expect(frame(opened).id).toBe(id)
    const set = (items: unknown, el: string = frame(opened).id) =>
      runTxn(opened, { ops: [{ op: 'setSmartArtItems', target: { slide: 0, el }, items }] })
    const edited = set(['a', { text: 'B', children: [{ text: 'b1' }] }])
    expect(edited.failures ?? []).toEqual([])
    expect((edited.records![0]!.after as { elementId: string }).elementId).toBe(frame(opened).id)
    expect(frame(opened).diagram?.items).toEqual([
      { text: 'a' },
      { text: 'B', children: [{ text: 'b1' }] },
    ])
    expect(diagramParts(opened)).toHaveLength(5)

    // the same items again, no items, and an element that is not such a diagram
    expect(set(['a', { text: 'B', children: [{ text: 'b1' }] }]).applied).toBe(false)
    expect(set([]).applied).toBe(false)
    expect(set([{ text: 1 }]).applied).toBe(false)
    const box = textBox(opened, [para('x')])
    const refused = set(['x'], box.id)
    expect(refused.applied).toBe(false)
    expect(refused.failures![0]!.error).toMatch(/not a diagram this app can rewrite/)
    expect(frame(opened).diagram?.items).toHaveLength(2)
  })

  it('is refused when "real" is not a boolean, and nothing changes', async () => {
    const opened = await deck()
    textBox(opened, [para('Plan'), para('Do')])
    for (const op of [
      {
        op: 'addSmartArt',
        target: { slide: 0 },
        layout: 'process',
        items: ['a'],
        offset: BOX,
        real: 'yes',
      },
    ]) {
      const r = runTxn(opened, { ops: [op] })
      expect(r.applied, op.layout).toBe(false)
      expect(r.failures![0]!.error).toMatch(
        /"real": true is available for "layout": "list" \/ "process" \/ "cycle" \/ "hierarchy" \/ "pyramid" \/ "matrix" \/ "venn"; leave it out/,
      )
    }
    expect(opened.deck.slides[0]!.elements).toHaveLength(1)
    expect(diagramParts(opened)).toEqual([])
  })

  it('a failed transaction leaves no diagram parts behind', async () => {
    const opened = await deck()
    const r = runTxn(opened, {
      ops: [
        {
          op: 'addSmartArt',
          target: { slide: 0 },
          layout: 'process',
          items: ['a'],
          offset: BOX,
          real: true,
        },
        { op: 'setSmartArtItems', target: { slide: 0, el: 'nope' }, items: ['x'] },
      ],
    })
    expect(r.applied).toBe(false)
    expect(diagramParts(opened)).toEqual([])
    expect(opened.archive.readText('[Content_Types].xml')).not.toContain('diagram')
  })
})

describe('a real diagram follows its frame', () => {
  const FRAME = { x: M, y: M, cx: 6 * M, cy: 2 * M }
  async function withDiagram() {
    const opened = await deck()
    const r = runTxn(opened, {
      ops: [
        {
          op: 'addSmartArt',
          target: { slide: 0 },
          layout: 'process',
          items: ['One', 'Two', 'Three'],
          offset: FRAME,
          real: true,
        },
      ],
    })
    return { opened, id: r.records![0]!.created![0]! }
  }
  const frame = (opened: OpenedPptx, slide = 0) =>
    opened.deck.slides[slide]!.elements.find((e) => e.type === 'passthrough') as PassthroughElement
  const resize = (opened: OpenedPptx, cx: number, cy: number) =>
    runTxn(opened, {
      ops: [
        {
          op: 'setTransform',
          target: { slide: 0, el: frame(opened).id },
          box: { ...FRAME, cx, cy },
        },
      ],
    })
  /** the steps as the render tree draws them: width and height in px, in a 1280 px slide */
  const steps = (opened: OpenedPptx) => {
    const rs = buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, { fitWidthPx: 1280 })
    const group = rs.nodes.find((n) => n.type === 'group') as GroupRenderNode
    return group.children
      .filter((c) => c.type === 'shape' && (c as ShapeRenderNode).presetGeometry === 'roundRect')
      .map((c) => ({ w: c.box.w, h: c.box.h }))
  }
  const drawingOf = (opened: OpenedPptx, slide = 0) => {
    const path = opened.deck.slides[slide]!.path
    const rels = [...opened.archive.readRels(path).values()]
    const target = rels.find((r) => r.type === DGM_REL_TYPES.drawing)!.target
    return opened.archive.readText(`ppt/diagrams/${target.split('/').pop()}`)!
  }
  const stepWidth = (drawing: string) => Number(/<a:ext cx="(\d+)"/.exec(drawing)![1])

  it('a taller frame re-flows the steps: they keep their proportions instead of stretching', async () => {
    const { opened } = await withDiagram()
    const before = steps(opened)
    expect(before[0]!.h / before[0]!.w).toBeCloseTo(0.6, 3)
    expect(resize(opened, 6 * M, 4 * M).failures ?? []).toEqual([])
    const after = steps(opened)
    // twice as tall a frame leaves a step as it was; a stretched group would double its height
    expect(after[0]!.w).toBeCloseTo(before[0]!.w, 3)
    expect(after[0]!.h).toBeCloseTo(before[0]!.h, 3)
    // a narrower frame makes them narrower, in proportion
    resize(opened, 3 * M, 4 * M)
    const narrow = steps(opened)
    expect(narrow[0]!.w).toBeCloseTo(before[0]!.w / 2, 3)
    expect(narrow[0]!.h / narrow[0]!.w).toBeCloseTo(0.6, 3)
    // what is drawn is what a reopen draws
    const reopened = await openPptx(await savePptx(opened))
    expect(steps(reopened)).toEqual(narrow)
  })

  it('the resize itself brings the cached drawing up to date, so a copy or a duplicate made at any time carries it', async () => {
    const { opened } = await withDiagram()
    expect(stepWidth(drawingOf(opened))).toBe(Math.round((6 * M) / 3.8))
    resize(opened, 3 * M, 2 * M)
    // before any save
    expect(stepWidth(drawingOf(opened))).toBe(Math.round((3 * M) / 3.8))
    const slide = opened.deck.slides[0]!
    const clip = copyElementData(opened, slide, frame(opened))
    const bundled = Object.entries(clip.parts ?? {}).find(([p]) => p.includes('drawing'))![1]
    expect(stepWidth(Buffer.from(bundled, 'base64').toString('utf8'))).toBe(
      Math.round((3 * M) / 3.8),
    )
    // after a save, resized again and saved again: the archive holds what the file holds
    await savePptx(opened)
    resize(opened, 4 * M, 2 * M)
    const zip = await JSZip.loadAsync(await savePptx(opened))
    const saved = await zip.file('ppt/diagrams/drawing1.xml')!.async('string')
    expect(drawingOf(opened)).toBe(saved)
    expect(stepWidth(saved)).toBe(Math.round((4 * M) / 3.8))
    runTxn(opened, { ops: [{ op: 'duplicateSlide', target: { slide: 0 } }] })
    expect(drawingOf(opened, 1)).toBe(saved)
    const other = await deck()
    const again = copyElementData(opened, opened.deck.slides[0]!, frame(opened))
    pasteElements(other, 0, [again], { dx: 0, dy: 0 })
    expect(drawingOf(other)).toBe(saved)
  })

  it('a resize that is rolled back leaves the drawing and the shapes as they were', async () => {
    const { opened } = await withDiagram()
    const drawing = drawingOf(opened)
    const before = steps(opened)
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setTransform',
          target: { slide: 0, el: frame(opened).id },
          box: { ...FRAME, cx: 3 * M },
        },
        { op: 'setSmartArtItems', target: { slide: 0, el: 'nope' }, items: ['x'] },
      ],
    })
    expect(r.applied).toBe(false)
    expect(drawingOf(opened)).toBe(drawing)
    expect(steps(opened)).toEqual(before)
  })

  // a frame changed by a path that reparses the slide: nothing but the drawing itself says it is stale
  describe('after a slide size change', () => {
    const half = async () => {
      const made = await withDiagram()
      const size = { ...made.opened.deck.size }
      const r = runTxn(made.opened, {
        ops: [{ op: 'setSlideSize', cx: size.cx / 2, cy: size.cy / 2 }],
      })
      expect(r.failures ?? []).toEqual([])
      return { ...made, size }
    }
    const expected = (opened: OpenedPptx, slide = 0) => {
      const { cx, cy } = frame(opened, slide).transform.offset
      const rels = [...opened.archive.readRels(opened.deck.slides[slide]!.path).values()]
      const data = rels
        .find((r) => r.type === DGM_REL_TYPES.data)!
        .target.split('/')
        .pop()
      return buildDgmDrawingXml(
        'basicProcess',
        opened.archive.readText(`ppt/diagrams/${data}`)!,
        cx,
        cy,
      )
    }

    it('the drawing part and the render nodes are those of the scaled frame', async () => {
      const { opened } = await withDiagram()
      const before = steps(opened)
      const old = drawingOf(opened)
      const size = { ...opened.deck.size }
      runTxn(opened, { ops: [{ op: 'setSlideSize', cx: size.cx / 2, cy: size.cy / 2 }] })
      expect(frame(opened).transform.offset.cx).not.toBe(FRAME.cx)
      expect(drawingOf(opened)).not.toBe(old)
      expect(drawingOf(opened)).toBe(expected(opened))
      // drawn in a slide half as wide, at the same 1280 px: the steps keep their look
      const after = steps(opened)
      expect(after).toHaveLength(3)
      expect(after[0]!.h / after[0]!.w).toBeCloseTo(before[0]!.h / before[0]!.w, 3)
      const zip = await JSZip.loadAsync(await savePptx(opened))
      expect(await zip.file('ppt/diagrams/drawing1.xml')!.async('string')).toBe(expected(opened))
    })

    it('a duplicate and a copy made afterwards carry the drawing of the scaled frame', async () => {
      const { opened } = await half()
      runTxn(opened, { ops: [{ op: 'duplicateSlide', target: { slide: 0 } }] })
      expect(drawingOf(opened, 1)).toBe(expected(opened, 1))
      const clip = copyElementData(opened, opened.deck.slides[0]!, frame(opened))
      const bundled = Object.entries(clip.parts ?? {}).find(([p]) => p.includes('drawing'))![1]
      expect(Buffer.from(bundled, 'base64').toString('utf8')).toBe(expected(opened))
      const other = await deck()
      pasteElements(other, 0, [clip], { dx: 0, dy: 0 })
      expect(drawingOf(other)).toBe(expected(opened))
    })

    it('a size change that is rolled back leaves the frame, the drawing and the shapes as they were', async () => {
      const { opened } = await withDiagram()
      const [drawing, before] = [drawingOf(opened), steps(opened)]
      const r = runTxn(opened, {
        ops: [
          { op: 'setSlideSize', cx: opened.deck.size.cx / 2, cy: opened.deck.size.cy / 2 },
          { op: 'setSmartArtItems', target: { slide: 0, el: 'nope' }, items: ['x'] },
        ],
      })
      expect(r.applied).toBe(false)
      expect(frame(opened).transform.offset).toEqual(FRAME)
      expect(drawingOf(opened)).toBe(drawing)
      expect(steps(opened)).toEqual(before)
    })
  })

  it('Undo of a size change, as the app keeps history, restores frame, drawing and shapes, and Redo the scaled ones', async () => {
    const { opened } = await withDiagram()
    // the app's history: the slides cloned and the archive's entries, taken before the edit
    const take = () => ({
      slides: structuredClone(opened.deck.slides),
      entries: new Map(opened.archive.entries),
      size: { ...opened.deck.size },
    })
    const restore = (snap: ReturnType<typeof take>) => {
      opened.deck.slides = structuredClone(snap.slides)
      opened.deck.size = { ...snap.size }
      opened.archive.entries.clear()
      for (const [k, v] of snap.entries) opened.archive.entries.set(k, v)
    }
    const [drawing, before] = [drawingOf(opened), steps(opened)]
    const undo = take()
    runTxn(opened, {
      ops: [{ op: 'setSlideSize', cx: opened.deck.size.cx / 2, cy: opened.deck.size.cy / 2 }],
    })
    const [scaled, after] = [drawingOf(opened), steps(opened)]
    const redo = take()
    restore(undo)
    expect(frame(opened).transform.offset).toEqual(FRAME)
    expect(drawingOf(opened)).toBe(drawing)
    expect(steps(opened)).toEqual(before)
    // restored whole: there is nothing for the sync to do
    expect(syncDiagramFrames(opened)).toBe(false)
    restore(redo)
    expect(drawingOf(opened)).toBe(scaled)
    expect(steps(opened)).toEqual(after)
    expect(syncDiagramFrames(opened)).toBe(false)
  })

  it('a deck of ours opened and saved untouched is written back byte for byte', async () => {
    const { opened } = await withDiagram()
    const first = await savePptx(opened)
    const reopened = await openPptx(first)
    const entries = async (bytes: Uint8Array) => {
      const zip = await JSZip.loadAsync(bytes)
      const names = Object.keys(zip.files).filter((n) => !n.endsWith('/'))
      return Promise.all(names.map(async (n) => [n, await zip.file(n)!.async('base64')] as const))
    }
    const before = new Map(reopened.archive.entries)
    // drawn and copied on the way, as the app does
    steps(reopened)
    copyElementData(reopened, reopened.deck.slides[0]!, frame(reopened))
    expect(await entries(await savePptx(reopened))).toEqual(await entries(first))
    // the sync wrote nothing: every part is the very buffer that was read
    for (const [path, bytes] of reopened.archive.entries) expect(bytes, path).toBe(before.get(path))
  })
})

describe('format ops on a real diagram', () => {
  async function withDiagram() {
    const opened = await deck()
    const r = runTxn(opened, {
      ops: [
        {
          op: 'addSmartArt',
          target: { slide: 0 },
          layout: 'process',
          items: ['One', 'Two', 'Three'],
          offset: BOX,
          real: true,
        },
      ],
    })
    return { opened, id: r.records![0]!.created![0]! }
  }
  const part = (opened: OpenedPptx, name: string) =>
    opened.archive.readText(`ppt/diagrams/${name}1.xml`)!
  const run = (opened: OpenedPptx, op: Record<string, unknown>) => runTxn(opened, { ops: [op] })
  const frame = (opened: OpenedPptx) =>
    opened.deck.slides[0]!.elements.find((e) => e.type === 'passthrough') as PassthroughElement

  it("setFill, setStroke and setFont are laid on the diagram's own parts, for every step", async () => {
    const { opened, id } = await withDiagram()
    const target = { slide: 0, el: id }
    expect(run(opened, { op: 'setFill', target, fill: '#1F7A4D' }).failures ?? []).toEqual([])
    expect(
      run(opened, { op: 'setStroke', target, stroke: { color: '#112233', widthEmu: 12700 } })
        .failures ?? [],
    ).toEqual([])
    expect(
      run(opened, { op: 'setFont', target, font: { bold: true, color: '#FFCC00' } }).failures ?? [],
    ).toEqual([])
    expect(part(opened, 'colors')).toContain(
      '<dgm:fillClrLst meth="repeat"><a:srgbClr val="1F7A4D"/></dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:srgbClr val="112233"/></dgm:linClrLst>',
    )
    expect(
      part(opened, 'data').match(/<a:rPr b="1"><a:solidFill><a:srgbClr val="FFCC00"\/>/g),
    ).toHaveLength(3)
    // the size stays the layout's: the data part states none
    expect(part(opened, 'data')).not.toContain('sz=')
    // the element is the one it was, and what the deck draws and carries is the formatted diagram
    expect(frame(opened).id).toBe(id)
    expect(part(opened, 'drawing')).toBe(frame(opened).diagram!.drawn)
    expect(part(opened, 'drawing').match(/<a:srgbClr val="1F7A4D"\/>/g)).toHaveLength(3)
    const reopened = await openPptx(await savePptx(opened))
    expect(frame(reopened).diagram!.drawn).toBe(part(opened, 'drawing'))
  })

  it('what a diagram cannot take is refused and changes nothing', async () => {
    const { opened, id } = await withDiagram()
    const target = { slide: 0, el: id }
    const before = new Map(opened.archive.entries)
    for (const op of [
      { op: 'setFill', target, fill: 'none' },
      {
        op: 'setFill',
        target,
        fill: {
          stops: [
            { pos: 0, color: '#000000' },
            { pos: 1, color: '#FFFFFF' },
          ],
        },
      },
      { op: 'setStroke', target, stroke: null },
      { op: 'setFont', target, font: { fontSizePt: 40 } },
      { op: 'setEffects', target, effects: { shadow: null } },
    ])
      expect(run(opened, op).applied, JSON.stringify(op)).toBe(false)
    for (const [path, bytes] of opened.archive.entries) expect(bytes, path).toBe(before.get(path))
  })

  it('a formatted diagram follows a resize and a slide size change, and a rollback takes a pick back', async () => {
    const { opened, id } = await withDiagram()
    const target = { slide: 0, el: id }
    run(opened, { op: 'setFill', target, fill: '#1F7A4D' })
    run(opened, { op: 'setTransform', target, box: { ...BOX, cx: 3 * M } })
    expect(part(opened, 'drawing')).toBe(frame(opened).diagram!.drawn)
    expect(part(opened, 'drawing')).toContain('1F7A4D')
    run(opened, { op: 'setSlideSize', cx: opened.deck.size.cx / 2, cy: opened.deck.size.cy / 2 })
    expect(part(opened, 'drawing')).toBe(frame(opened).diagram!.drawn)
    expect(part(opened, 'drawing')).toContain('1F7A4D')
    const [colors, drawing] = [part(opened, 'colors'), part(opened, 'drawing')]
    const r = runTxn(opened, {
      ops: [
        { op: 'setFill', target: { slide: 0, el: frame(opened).id }, fill: '#000000' },
        { op: 'setSmartArtItems', target: { slide: 0, el: 'nope' }, items: ['x'] },
      ],
    })
    expect(r.applied).toBe(false)
    expect(part(opened, 'colors')).toBe(colors)
    expect(part(opened, 'drawing')).toBe(drawing)
    expect(frame(opened).diagram!.drawn).toBe(drawing)
  })

  // the ribbon sends a whole outline with every pick: the colour it shows for the first step
  // (resolved from the theme), with the weight or the dash just picked
  it('an outline weight or dash pick is refused whole: the theme-linked outline colour is left as it is', async () => {
    const { opened, id } = await withDiagram()
    const target = { slide: 0, el: id }
    const step = frame(opened).previewShapes!.find(
      (s) => (s as TextElement).presetGeometry === 'roundRect',
    ) as TextElement
    const shown = (step.stroke!.fill as { color: string }).color
    const before = new Map(opened.archive.entries)
    for (const stroke of [
      { color: shown, widthEmu: 38100 },
      { color: shown, widthEmu: 12700, dash: 'dash' },
      // a colour picked along with a weight the diagram cannot take: nothing of it is written
      { color: '#FF0000', widthEmu: 38100 },
    ]) {
      const r = run(opened, { op: 'setStroke', target, stroke })
      expect(r.applied, JSON.stringify(stroke)).toBe(false)
    }
    expect(part(opened, 'colors')).toContain(
      '<dgm:linClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:linClrLst>',
    )
    for (const [path, bytes] of opened.archive.entries) expect(bytes, path).toBe(before.get(path))
    // the colour alone, at the weight the steps have, is a pick it takes
    expect(
      run(opened, { op: 'setStroke', target, stroke: { color: '#FF0000', widthEmu: 12700 } })
        .applied,
    ).toBe(true)
  })

  it('a font op is taken only when all it carries is what a diagram takes, or asks for nothing', async () => {
    const { opened, id } = await withDiagram()
    const target = { slide: 0, el: id }
    const before = new Map(opened.archive.entries)
    // a setting the text of a diagram has no place for, beside one it takes
    for (const font of [
      { bold: true, kernPt: 12 },
      { bold: true, kernPt: 0 },
      { bold: true, lang: 'fr-FR' },
      { bold: true, noProof: true },
      { underline: true, underlineStyle: 'dbl' },
      { bold: true, underlineStyle: 'sng' },
      { bold: true, somethingNew: 1 },
    ]) {
      expect(run(opened, { op: 'setFont', target, font }).applied, JSON.stringify(font)).toBe(false)
      for (const [path, bytes] of opened.archive.entries) expect(bytes, path).toBe(before.get(path))
    }
    // the Font dialog's plain underline: on, with the single style named
    expect(
      run(opened, { op: 'setFont', target, font: { underline: true, underlineStyle: 'sng' } })
        .applied,
    ).toBe(true)
    expect(part(opened, 'data').match(/<a:rPr u="sng"\/>/g)).toHaveLength(3)
    // what the app sends for the settings a dialog left alone, and for ones switched off
    expect(
      run(opened, {
        op: 'setFont',
        target,
        font: {
          italic: true,
          kernPt: undefined,
          lang: undefined,
          strike: false,
          cap: 'none',
          letterSpacingPt: 0,
          baselinePct: 0,
          underlineColor: null,
          shadow: null,
        },
      }).applied,
    ).toBe(true)
    expect(part(opened, 'data').match(/<a:rPr u="sng" i="1"\/>/g)).toHaveLength(3)
  })

  it('a weight pick is refused as well when the outline colour of the steps does not resolve', async () => {
    const { opened, id } = await withDiagram()
    const target = { slide: 0, el: id }
    // what a deck without a theme gives: the steps come without an outline to read
    for (const s of frame(opened).previewShapes!) delete (s as TextElement).stroke
    const before = new Map(opened.archive.entries)
    expect(
      run(opened, { op: 'setStroke', target, stroke: { color: '#000000', widthEmu: 38100 } })
        .applied,
    ).toBe(false)
    for (const [path, bytes] of opened.archive.entries) expect(bytes, path).toBe(before.get(path))
    expect(
      run(opened, { op: 'setStroke', target, stroke: { color: '#000000', widthEmu: 12700 } })
        .applied,
    ).toBe(true)
  })

  it('a pick that names what the steps already show changes nothing: a theme colour is not replaced by its own value', async () => {
    const { opened, id } = await withDiagram()
    const target = { slide: 0, el: id }
    const step = frame(opened).previewShapes!.find(
      (s) => (s as TextElement).presetGeometry === 'roundRect',
    ) as TextElement
    const fill = (step.fill as { color: string }).color
    const before = new Map(opened.archive.entries)
    expect(run(opened, { op: 'setFill', target, fill }).applied).toBe(false)
    expect(run(opened, { op: 'setFont', target, font: { bold: false } }).applied).toBe(false)
    // a size carried along with a colour (the Font dialog sends both): the size it shows is no
    // pick, a different one is, and then nothing of the op is written
    const run0 = frame(opened)
      .previewShapes!.flatMap((s) => (s as TextElement).text?.paragraphs ?? [])
      .flatMap((p) => p.runs)
      .find((r) => r.text === 'One')!
    expect(
      run(opened, { op: 'setFont', target, font: { color: '#00FF00', fontSizePt: 12 } }).applied,
    ).toBe(false)
    for (const [path, bytes] of opened.archive.entries) expect(bytes, path).toBe(before.get(path))
    expect(
      run(opened, {
        op: 'setFont',
        target,
        font: { color: '#00FF00', fontSizePt: run0.fontSize, bold: false },
      }).applied,
    ).toBe(true)
    // only the colour was a pick: bold, which the text is not, is not written as an override
    expect(part(opened, 'data')).toContain(
      '<a:rPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:rPr>',
    )
    expect(part(opened, 'data')).not.toContain('b="0"')
  })
})
