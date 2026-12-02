import { describe, expect, it, vi } from 'vitest'
import {
  addDiagram,
  createBlankPptx,
  openPptx,
  setDiagramPicture,
  solidPng,
  type PassthroughElement,
} from '@genoffice/pptx-engine'
import { buildRenderSlide } from '@genoffice/pptx-render'
import type { GroupRenderNode } from '@genoffice/pptx-render'
import type { ActionCtx } from '../src/renderer/action-context'
import { renderSlideToSvg } from '../src/renderer/export-svg'
import { diagramOf, emptySmartArtNodes, smartArtNodeAt } from '../src/renderer/smartart-design'
import {
  emptySlotAt,
  fillSmartArtPicture,
  slotIconBox,
  smartArtPictureTarget,
} from '../src/renderer/smartart-picture'

vi.mock('../src/renderer/active-edit', () => ({
  flushActiveEdit: vi.fn(async () => {}),
  editCommitted: vi.fn(async () => {}),
}))

const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  'base64',
)
const BOX = { x: 2032000, y: 719666, cx: 8128000, cy: 5418667 }

async function rendered(
  layout: 'verticalPictureAccentList' | 'radialList',
  fill?: number[] | null,
) {
  const opened = await openPptx(await createBlankPptx())
  const added = addDiagram(opened, 0, { layout, items: ['One', 'Two', 'Three'], offset: BOX })!
  if (fill !== undefined)
    setDiagramPicture(opened, 0, added.elementId, fill ?? undefined, { bytes: PNG, ext: 'png' })
  const slide = buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, { fitWidthPx: 1280 })
  const el = opened.deck.slides[0]!.elements.at(-1) as PassthroughElement
  return { slide, node: diagramOf(slide.nodes.find((n) => n.sourceId === el.id))! }
}

describe('the picture places of a diagram', () => {
  it('are in the render tree, one an item, and a click on its icon finds the empty one', async () => {
    const { node } = await rendered('verticalPictureAccentList', [1])
    const slots = node.smartArt.slots!
    expect(slots.map((s) => [s.path, s.filled])).toEqual([
      [[0], false],
      [[1], true],
      [[2], false],
    ])
    const icon = slotIconBox(slots[0]!)
    expect(icon.size).toBeCloseTo(0.4 * Math.min(slots[0]!.w, slots[0]!.h))
    const mid = (s: (typeof slots)[number]) => [s.x + s.w / 2, s.y + s.h / 2] as const
    expect(emptySlotAt(node, ...mid(slots[0]!))?.path).toEqual([0])
    // a filled place has no icon to click, and the rim of an empty one is not its icon
    expect(emptySlotAt(node, ...mid(slots[1]!))).toBeNull()
    expect(emptySlotAt(node, slots[0]!.x + 1, slots[0]!.y + slots[0]!.h / 2)).toBeNull()
    // the place is part of what shows its item: a click on it picks the item
    expect(smartArtNodeAt(node, slots[2]!.x + 2, slots[2]!.y + slots[2]!.h / 2)).toEqual([2])
  })

  it('the [Text] prompt of an empty item is on the shape that holds its text, never on its picture place', async () => {
    // Vertical Picture Accent List's bar is turned half way round with its text upright
    for (const layout of [
      'verticalPictureAccentList',
      'continuousPictureList',
      'bendingPictureAccentList',
      'radialList',
    ] as const) {
      const opened = await openPptx(await createBlankPptx())
      addDiagram(opened, 0, { layout, items: ['One', '', 'Three'], offset: BOX })
      const slide = buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, { fitWidthPx: 1280 })
      const node = diagramOf(slide.nodes.at(-1))!
      const prompts = emptySmartArtNodes(node)
      expect(
        prompts.map((n) => n.path),
        layout,
      ).toEqual([[1]])
      const slots = node.smartArt.slots!
      // the prompt is set in the middle of its box: that point is in no picture place's icon
      for (const n of prompts) {
        const [x, y] = [n.x + n.w / 2, n.y + n.h / 2]
        for (const slot of slots) {
          const icon = slotIconBox(slot)
          const inside =
            x >= icon.x && x <= icon.x + icon.size && y >= icon.y && y <= icon.y + icon.size
          expect(inside, layout).toBe(false)
        }
      }
    }
  })

  it('show their picture where the slide is drawn, and nothing of the icon where it is exported', async () => {
    const filled = await rendered('radialList', null)
    expect(filled.node.smartArt.slots).toMatchObject([{ filled: true }])
    expect(filled.node.smartArt.slots![0]!.path).toBeUndefined()
    const fills = filled.node.children.map((c) => (c as { fill?: { kind: string } }).fill?.kind)
    expect(fills.filter((kind) => kind === 'image')).toHaveLength(1)
    const empty = await rendered('radialList')
    const { svg } = await renderSlideToSvg(empty.slide, new Map())
    expect(svg).not.toContain('M3 4h18')
  })

  it('a picture wider than its place is drawn cut at the sides, as it is stored', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = addDiagram(opened, 0, {
      layout: 'verticalPictureAccentList',
      items: ['One', 'Two'],
      offset: BOX,
    })!
    setDiagramPicture(opened, 0, added.elementId, [0], {
      bytes: solidPng(90, 30, [9, 9, 9]),
      ext: 'png',
    })
    const slide = buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, { fitWidthPx: 1280 })
    const fills = diagramOf(slide.nodes.at(-1))!.children.map(
      (c) => (c as { fill?: { kind: string; fillRect?: { l?: number; r?: number } } }).fill,
    )
    const picture = fills.find((f) => f?.kind === 'image')!
    // the fill reaches one place-width past the round place at each side
    expect(picture.fillRect).toMatchObject({ l: -1, r: -1 })
  })

  it('the commands act on the picked item, or on the one place of a diagram that has one', async () => {
    const { node } = await rendered('verticalPictureAccentList', [1])
    const sel = (pick?: number[]) =>
      ({
        selectedNode: node as GroupRenderNode,
        smartArtPick: pick ? { sourceId: node.sourceId, path: pick } : null,
      }) as unknown as ActionCtx
    expect(smartArtPictureTarget(sel())).toBeNull()
    expect(smartArtPictureTarget(sel([1]))).toEqual({
      sourceId: node.sourceId,
      path: [1],
      filled: true,
    })
    expect(smartArtPictureTarget(sel([0]))?.filled).toBe(false)
    const radial = (await rendered('radialList')).node
    expect(
      smartArtPictureTarget({ selectedNode: radial, smartArtPick: null } as unknown as ActionCtx),
    ).toEqual({ sourceId: radial.sourceId, filled: false })
    // a locked diagram keeps its place, for the menu to show greyed; its icon is not a target
    const locked = { ...radial, locked: true } as GroupRenderNode
    expect(
      smartArtPictureTarget({ selectedNode: locked, smartArtPick: null } as unknown as ActionCtx),
    ).toEqual({ sourceId: radial.sourceId, filled: false })
    expect(diagramOf(locked)).toBeNull()
    // an item of a Radial List has no place of its own
    expect(
      smartArtPictureTarget({
        selectedNode: radial,
        smartArtPick: { sourceId: radial.sourceId, path: [0] },
      } as unknown as ActionCtx),
    ).toBeNull()
  })

  it('a file picked for a place goes in as one edit, and the item stays picked', async () => {
    const smartArtEdit = vi.fn(async () => ({ slide: { nodes: [] }, sourceId: 'd' }))
    const pickPictureFile = vi.fn(async () => ({ base64: 'AAAA', ext: 'png' }))
    vi.stubGlobal('window', { slidesApi: { smartArtEdit, pickPictureFile } })
    const setSmartArtPick = vi.fn()
    const ctx = {
      current: 2,
      selectedIds: ['d'],
      applySlide: vi.fn(),
      setSelectedIds: vi.fn(),
      setSmartArtPick,
      setDirty: vi.fn(),
      setStatus: vi.fn(),
    } as unknown as ActionCtx
    ;(ctx as { latest: () => ActionCtx }).latest = () => ctx
    await fillSmartArtPicture(ctx, 'd', [1])
    expect(smartArtEdit).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceId: 'd',
      edit: { kind: 'picture', node: [1], base64: 'AAAA', ext: 'png' },
    })
    expect(setSmartArtPick).toHaveBeenLastCalledWith({ sourceId: 'd', path: [1] })
    // nothing picked in the dialog: nothing sent
    pickPictureFile.mockResolvedValueOnce(null as never)
    await fillSmartArtPicture(ctx, 'd')
    expect(smartArtEdit).toHaveBeenCalledTimes(1)
    vi.unstubAllGlobals()
  })
})
