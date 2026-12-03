import { describe, expect, it } from 'vitest'
import { addDiagram, createBlankPptx, openPptx, savePptx } from '@genoffice/pptx-engine'
import { buildRenderSlide, type GroupRenderNode, type ShapeRenderNode } from '../src/index'

describe('a real diagram in the render tree', () => {
  it('is a group marked with its layout and items, its shapes laid out in the frame', async () => {
    const opened = await openPptx(await createBlankPptx())
    const frame = { x: 914400, y: 914400, cx: 6096000, cy: 1828800 }
    // words short enough that the fonts this test lacks do not decide where a line breaks
    addDiagram(opened, 0, { layout: 'basicProcess', items: ['One', 'Two', 'Six'], offset: frame })
    const { deck } = await openPptx(await savePptx(opened))
    const rs = buildRenderSlide(deck.slides[0]!, deck.size, { fitWidthPx: 1280 })
    const node = rs.nodes.find((n) => n.type === 'group') as GroupRenderNode
    expect(node.smartArt).toEqual({
      layout: 'basicProcess',
      items: [{ text: 'One' }, { text: 'Two' }, { text: 'Six' }],
      nodes: [0, 1, 2].map((i) => expect.objectContaining({ path: [i] })),
      ids: [expect.any(String), expect.any(String), expect.any(String)],
      accent: 1,
      colors: 'accent1',
      style: 'simple',
    })
    // each item's place is its step's box, in the group's own space
    const first = node.smartArt!.nodes[0]!
    expect(first.x).toBeGreaterThanOrEqual(0)
    expect(first.x + first.w).toBeLessThan(node.box.w / 2)
    const px = 1280 / deck.size.cx
    expect(node.box.w).toBeCloseTo(frame.cx * px, 3)
    const shapes = node.children.filter((c) => c.type === 'shape') as ShapeRenderNode[]
    const steps = shapes.filter((s) => s.presetGeometry === 'roundRect')
    expect(steps).toHaveLength(3)
    expect(shapes.filter((s) => s.presetGeometry === 'rightArrow')).toHaveLength(2)
    // the steps span the frame and are filled from the theme
    expect(steps[0]!.box.x).toBeCloseTo(0, 3)
    expect(steps[2]!.box.x + steps[2]!.box.w).toBeCloseTo(node.box.w, 1)
    for (const s of steps) expect(s.fill.kind).toBe('solid')
    const words = node.children.flatMap((c) =>
      ((c as ShapeRenderNode).text?.lines ?? []).map((l) => l.runs.map((r) => r.text).join('')),
    )
    expect(words.filter(Boolean)).toEqual(['One', 'Two', 'Six'])
  })
})
