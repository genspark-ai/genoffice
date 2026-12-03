import { describe, it, expect } from 'vitest'
import {
  addTable,
  createBlankPptx,
  editTableCellText,
  openPptx,
  setElementEffects,
  setTableCellMargins,
} from '@genoffice/pptx-engine'
import { buildRenderSlide } from '../src/index'
import type { TableRenderNode } from '../src/render-tree'

const FIT = 1280

describe('cell margins in the drawn table', () => {
  it('the text insets follow the margins, and wide margins leave the text less room', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = addTable(opened, 0, {
      rows: 1,
      cols: 2,
      offset: { x: 0, y: 0, cx: 2000000, cy: 400000 },
    })!
    const text = 'several words that wrap inside a narrow table cell'
    for (const col of [0, 1])
      editTableCellText(r.slide, r.elementId, 0, col, [{ runs: [{ text, fontSize: 12 }] }])
    const wide = { l: 137160, r: 137160, t: 137160, b: 137160 }
    expect(setTableCellMargins(r.slide, r.elementId, [{ row: 0, col: 1 }], wide)).toBe(true)

    const rs = buildRenderSlide(r.slide, opened.deck.size, { fitWidthPx: FIT })
    const table = rs.nodes.find((n) => n.type === 'table') as TableRenderNode
    const [normal, padded] = table.cells
    const px = (emu: number) => (emu / 914400) * 96 * rs.scale
    expect(normal!.text!.insets.l).toBeCloseTo(px(91440), 3)
    expect(normal!.text!.insets.t).toBeCloseTo(px(45720), 3)
    for (const side of ['l', 'r', 't', 'b'] as const)
      expect(padded!.text!.insets[side]).toBeCloseTo(px(137160), 3)
    expect(padded!.text!.lines.length).toBeGreaterThanOrEqual(normal!.text!.lines.length)
    // the row grows to hold the taller padded cell
    expect(padded!.h).toBeGreaterThanOrEqual(
      padded!.text!.contentHeight + padded!.text!.insets.t + padded!.text!.insets.b - 0.01,
    )
  })
})

describe('a reflection in the render tree', () => {
  it('reaches the node in view px with its fade and size', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const { addElement } = await import('@genoffice/pptx-engine')
    const el = addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: 914400, cy: 914400 } })
    setElementEffects(slide, el.id, {
      reflection: { blurRad: 6350, startA: 0.52, endPos: 0.35, dist: 50800 },
    })
    const rs = buildRenderSlide(slide, opened.deck.size, { fitWidthPx: FIT })
    const node = rs.nodes[0] as { reflection?: Record<string, number> }
    expect(node.reflection).toMatchObject({ startAlpha: 0.52, endPos: 0.35 })
    expect(node.reflection!.distPx).toBeCloseTo((50800 / 914400) * 96 * rs.scale, 3)
  })
})

describe('a cell whose text block is centred across it', () => {
  it('says so in the drawn table, in every text direction', async () => {
    const { setTableCellAnchor, setTableCellVert } = await import('@genoffice/pptx-engine')
    const opened = await openPptx(await createBlankPptx())
    const r = addTable(opened, 0, {
      rows: 1,
      cols: 3,
      offset: { x: 0, y: 0, cx: 3000000, cy: 400000 },
    })!
    for (const col of [0, 1, 2])
      editTableCellText(r.slide, r.elementId, 0, col, [{ runs: [{ text: 'word', fontSize: 12 }] }])
    setTableCellAnchor(r.slide, r.elementId, 0, 0, 'middle', true)
    setTableCellAnchor(r.slide, r.elementId, 0, 1, 'middle', true)
    setTableCellVert(r.slide, r.elementId, [{ row: 0, col: 1 }], 'eaVert')
    const rs = buildRenderSlide(r.slide, opened.deck.size, { fitWidthPx: FIT })
    const table = rs.nodes.find((n) => n.type === 'table') as TableRenderNode
    expect(table.cells.map((c) => [c.text?.anchor, !!c.text?.anchorCtr])).toEqual([
      ['middle', true],
      ['middle', true],
      ['top', false],
    ])
  })
})
