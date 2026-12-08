import { describe, expect, it, vi } from 'vitest'
import {
  addDiagram,
  createBlankPptx,
  editDiagramNode,
  openPptx,
  savePptx,
  type PassthroughElement,
} from '@genoffice/pptx-engine'
import { buildRenderSlide } from '@genoffice/pptx-render'
import { renderSlideToSvg } from '../src/renderer/export-svg'
import type { GroupRenderNode, RenderNode } from '@genoffice/pptx-render'
import type { ActionCtx } from '../src/renderer/action-context'
import { smartArtPreviewShapes } from '../src/renderer/components/gallery-previews'
import { dblClickActionFor } from '../src/renderer/dblclick-action'
import { insertedStatusKey, isRealSmartArt } from '../src/renderer/smartart-convert'
import { fontTargets, selectionNodes } from '../src/renderer/selection-targets'
import {
  actionTarget,
  canSmartArtAction,
  canSmartArtBranch,
  changeLayoutChoices,
  colorChoiceLabel,
  colorChoiceSwatches,
  diagramOf,
  emptySmartArtLines,
  emptySmartArtNodes,
  smartArtInlineTarget,
  galleryLayoutOf,
  outlineLines,
  pickedSmartArtNode,
  QUICK_STYLE_LABEL,
  smartArtColorChoice,
  smartArtEdit,
  smartArtNodeAction,
  smartArtNodeAt,
  smartArtQuickStyle,
} from '../src/renderer/smartart-design'
import { tabStops } from '../src/renderer/tab-walk'
import { REAL_DIAGRAM_LAYOUTS } from '../../../packages/pptx-engine/src/smartart-layout'

vi.mock('../src/renderer/active-edit', () => ({
  flushActiveEdit: vi.fn(async () => {}),
  editCommitted: vi.fn(async () => {}),
}))

const child = (id: string) => ({ type: 'shape', sourceId: id, box: {} }) as unknown as RenderNode
const group = (over: Partial<GroupRenderNode> = {}) =>
  ({ type: 'group', sourceId: 'g', children: [child('a'), child('b')], ...over }) as GroupRenderNode
const diagram = () =>
  group({
    sourceId: 'd',
    smartArt: { layout: 'basicProcess', items: [{ text: 'One' }], nodes: [], ids: [] },
  })

describe('the item picked inside a real diagram', () => {
  const items = [
    { text: 'Plan', children: [{ text: 'Scope', children: [{ text: 'Budget' }] }] },
    { text: 'Build' },
  ]
  const node = diagramOf(
    group({
      sourceId: 'd',
      smartArt: {
        layout: 'basicProcess',
        items,
        ids: ['a', 'b', 'c', 'd'],
        nodes: [
          { path: [0], x: 0, y: 0, w: 100, h: 60 },
          { path: [1], x: 140, y: 0, w: 100, h: 60 },
        ],
      },
    }),
  )!

  it('reads the items as the lines of an outline, each with its place and level', () => {
    expect(outlineLines(items, ['a', 'b']).map((l) => l.id)).toEqual([
      'a',
      'b',
      undefined,
      undefined,
    ])
    expect(outlineLines(items)).toEqual([
      { path: [0], text: 'Plan', level: 0 },
      { path: [0, 0], text: 'Scope', level: 1 },
      { path: [0, 0, 0], text: 'Budget', level: 2 },
      { path: [1], text: 'Build', level: 0 },
    ])
  })

  it('shows [Text] in the shape that holds the text of an item with none, and nowhere else', () => {
    const some = diagramOf(
      group({
        sourceId: 'e',
        smartArt: {
          layout: 'targetList',
          items: [{ text: '' }, { text: 'Two', children: [{ text: '' }] }],
          ids: [],
          nodes: [
            { path: [0], x: 0, y: 0, w: 50, h: 50 },
            { path: [0], x: 60, y: 0, w: 100, h: 50, own: true },
            { path: [1], x: 60, y: 60, w: 100, h: 50, own: true },
          ],
        },
      }),
    )!
    expect(emptySmartArtNodes(some)).toEqual([{ path: [0], x: 60, y: 0, w: 100, h: 50, own: true }])
    // an empty assistant whose box lists its reports: the prompt would lie over them
    const withReports = {
      ...some,
      smartArt: {
        ...some.smartArt,
        items: [{ text: '', children: [{ text: 'Report' }] }],
        nodes: [{ path: [0], x: 0, y: 0, w: 100, h: 50, own: true as const, more: true as const }],
      },
    }
    expect(emptySmartArtNodes(withReports)).toEqual([])
    expect(emptySmartArtNodes(null)).toEqual([])
  })

  it('puts [Text] on the first line of a shape that lists what is under the empty item too', () => {
    const line = (top: number, text: string) => ({ top, height: 24, runs: [{ text }] })
    const textShape = (lines: object[]) => ({
      box: { x: 6, y: 56, w: 188, h: 88 },
      text: { lines, insets: { l: 10, t: 8, r: 10, b: 8 }, anchor: 'top' },
    })
    const shared = (children: object[], text = '') =>
      diagramOf(
        group({
          sourceId: 'f',
          children,
          smartArt: {
            layout: 'process',
            items: [{ text, children: [{ text: 'Detail' }] }],
            ids: [],
            nodes: [{ path: [0], x: 0, y: 50, w: 200, h: 100, own: true, more: true }],
          },
        } as never),
      )!
    const frame = { box: { x: 0, y: 50, w: 200, h: 100 } }
    // the item's own line is the first, empty; a line's top counts from inside the insets
    expect(
      emptySmartArtLines(shared([frame, textShape([line(0, ''), line(24, 'Detail')])])),
    ).toEqual([{ x: 16, y: 64, w: 168, h: 24, align: 'left', fontSize: 20 }])
    // an item with text of its own, a first line that is not empty, or no text shape: no prompt
    expect(
      emptySmartArtLines(shared([frame, textShape([line(0, ''), line(24, 'Detail')])], 'Plan')),
    ).toEqual([])
    expect(emptySmartArtLines(shared([frame, textShape([line(0, 'Detail')])]))).toEqual([])
    expect(emptySmartArtLines(shared([frame]))).toEqual([])
    expect(emptySmartArtLines(null)).toEqual([])
    // an empty item under it has the prompt on its own line too, after its bullet
    const under = shared(
      [frame, textShape([line(0, 'Plan'), { ...line(24, ''), marLPx: 18 }, line(48, 'Detail')])],
      'Plan',
    )
    under.smartArt.items[0]!.children = [{ text: '' }, { text: 'Detail' }]
    expect(emptySmartArtLines(under)).toEqual([
      { x: 34, y: 88, w: 150, h: 24, align: 'left', fontSize: 20 },
    ])
  })

  it('edits an item where it stands only when its text has a shape of its own, upright', () => {
    const node = diagramOf(
      group({
        sourceId: 'g',
        box: { x: 100, y: 40, w: 400, h: 200 },
        children: [
          {
            box: { x: 4, y: 4, w: 92, h: 52 },
            text: { lines: [{ top: 0, height: 30, runs: [] }] },
          },
        ],
        smartArt: {
          layout: 'process',
          items: [
            { text: 'Plan' },
            { text: '', children: [{ text: 'Detail' }] },
            { text: 'Turned' },
          ],
          ids: ['a', 'b', 'c', 'd'],
          nodes: [
            { path: [0], x: 0, y: 0, w: 100, h: 60, own: true },
            { path: [1], x: 140, y: 0, w: 100, h: 60, own: true, more: true },
            { path: [2], x: 280, y: 0, w: 100, h: 60, own: true, rot: 90 },
          ],
        },
      } as never),
    )!
    // the box is where the shape is on the slide; the size of the text is the drawn line's
    expect(smartArtInlineTarget(node, [0])).toEqual({
      sourceId: 'g',
      path: [0],
      id: 'a',
      text: 'Plan',
      box: { x: 100, y: 40, w: 100, h: 60 },
      fontSize: 25,
    })
    // text that shares its shape with what is under it, a turned shape, no shape at all
    expect(smartArtInlineTarget(node, [1])).toBeNull()
    expect(smartArtInlineTarget(node, [2])).toBeNull()
    expect(smartArtInlineTarget(node, [1, 0])).toBeNull()
    expect(
      smartArtInlineTarget({ ...node, smartArt: { ...node.smartArt, textOnly: true } }, [0]),
    ).toBeNull()
    // a turned or mirrored diagram: the editor would sit on the unturned frame
    expect(smartArtInlineTarget({ ...node, box: { ...node.box, rotationDeg: 30 } }, [0])).toBeNull()
    expect(smartArtInlineTarget({ ...node, box: { ...node.box, flipH: true } }, [0])).toBeNull()
  })

  it('edits one line of a shape that lists the item and what is under it', () => {
    const line = (top: number, more: object = {}) => ({ top, height: 24, runs: [], ...more })
    const node = diagramOf(
      group({
        sourceId: 'h',
        box: { x: 100, y: 40, w: 400, h: 200 },
        children: [
          { box: { x: 0, y: 0, w: 200, h: 120 } },
          {
            box: { x: 6, y: 6, w: 188, h: 108 },
            text: {
              // the item, a sub-item of two lines, another sub-item
              lines: [line(0), line(24), line(48, { paraStart: false }), line(72)],
              insets: { l: 10, t: 8, r: 10, b: 8 },
            },
          },
        ],
        smartArt: {
          layout: 'process',
          items: [{ text: 'Plan', children: [{ text: 'Scope it well' }, { text: 'Budget' }] }],
          ids: ['a', 'b', 'c'],
          nodes: [{ path: [0], x: 0, y: 0, w: 200, h: 120, own: true, more: true }],
        },
      } as never),
    )!
    // with no point: the item's own first line
    expect(smartArtInlineTarget(node, [0])).toEqual({
      sourceId: 'h',
      path: [0],
      id: 'a',
      text: 'Plan',
      box: { x: 116, y: 54, w: 168, h: 24 },
      fontSize: 20,
      align: 'left',
    })
    // a point on the second line of the first sub-item: that sub-item, both its lines
    expect(smartArtInlineTarget(node, [0], { x: 50, y: 6 + 8 + 60 })).toMatchObject({
      path: [0, 0],
      id: 'b',
      text: 'Scope it well',
      box: { x: 116, y: 78, w: 168, h: 48 },
    })
    expect(smartArtInlineTarget(node, [0], { x: 50, y: 6 + 8 + 80 })).toMatchObject({
      path: [0, 1],
      text: 'Budget',
    })
    // paragraphs that do not match the outline: left to the Text Pane
    const odd = {
      ...node,
      smartArt: { ...node.smartArt, items: [{ text: 'Plan', children: [{ text: 'Only one' }] }] },
    }
    expect(smartArtInlineTarget(odd, [0])).toBeNull()
    // an item of two paragraphs is edited as one: both are its own
    const two = {
      ...node,
      smartArt: {
        ...node.smartArt,
        items: [{ text: 'Plan', children: [{ text: 'Scope it well\nand more' }] }],
        ids: ['a', 'b'],
      },
    }
    expect(smartArtInlineTarget(two, [0], { x: 50, y: 6 + 8 + 80 })).toMatchObject({
      path: [0, 0],
      id: 'b',
      text: 'Scope it well\nand more',
      box: { x: 116, y: 78, w: 168, h: 72 },
    })
    expect(smartArtInlineTarget(two, [0])).toMatchObject({ path: [0], box: { y: 54, h: 24 } })
    // a line of the shape named by its own place: where an item demoted into it is edited on
    expect(smartArtInlineTarget(node, [0, 1])).toMatchObject({
      path: [0, 1],
      id: 'c',
      text: 'Budget',
      box: { x: 116, y: 126, w: 168, h: 24 },
    })
    expect(smartArtInlineTarget(node, [0, 5])).toBeNull()
    expect(smartArtInlineTarget(odd, [0, 0])).toBeNull()
  })

  it('an item demoted into the shape of the one before it is found there, and one added empty has its prompt and is kept in the file', async () => {
    const opened = await openPptx(await createBlankPptx())
    addDiagram(opened, 0, {
      layout: 'basicProcess',
      items: ['One', 'Two', 'Six'],
      offset: { x: 914400, y: 914400, cx: 6096000, cy: 1828800 },
    })
    const frame = opened.deck.slides[0]!.elements.find(
      (e) => e.type === 'passthrough' && e.kind === 'smartart',
    ) as PassthroughElement
    expect(editDiagramNode(opened, 0, frame.id, 'demote', [1])?.path).toEqual([0, 0])
    expect(editDiagramNode(opened, 0, frame.id, 'addAfter', [0, 0])?.path).toEqual([0, 1])
    const { deck } = await openPptx(await savePptx(opened))
    const slide = buildRenderSlide(deck.slides[0]!, deck.size, { fitWidthPx: 1280 })
    const drawn = diagramOf(slide.nodes.find((n) => n.type === 'group' && n.smartArt))!
    expect(outlineLines(drawn.smartArt.items).map((l) => l.text)).toEqual(['One', 'Two', '', 'Six'])
    expect(smartArtInlineTarget(drawn, [0, 0])).toMatchObject({ path: [0, 0], text: 'Two' })
    expect(smartArtInlineTarget(drawn, [0, 1])).toMatchObject({ path: [0, 1], text: '' })
    expect(emptySmartArtLines(drawn)).toHaveLength(1)
    expect(emptySmartArtNodes(drawn)).toEqual([])
  })

  it('finds the item under a point, and none between two shapes', () => {
    expect(smartArtNodeAt(node, 150, 30)).toEqual([1])
    expect(smartArtNodeAt(node, 120, 30)).toBeNull()
    // a shape turned a quarter is hit where it is drawn, not in its unturned box
    const turned = diagramOf(
      group({
        sourceId: 't',
        smartArt: {
          layout: 'verticalChevronList',
          items: [{ text: 'One' }],
          ids: [],
          nodes: [{ path: [0], x: 0, y: 40, w: 100, h: 20, rot: 90 }],
        },
      }),
    )!
    expect(smartArtNodeAt(turned, 50, 5)).toEqual([0])
    expect(smartArtNodeAt(turned, 5, 50)).toBeNull()
    expect(diagramOf(group())).toBeNull()
    expect(diagramOf({ ...node, locked: true } as GroupRenderNode)).toBeNull()
  })

  it('offers each action only where it applies, as PowerPoint greys the rest', () => {
    const at = (path: number[]) => ({ sourceId: 'd', path })
    // nothing picked: a shape is added at either end, nothing else has an item to act on
    expect(canSmartArtAction(node, null, 'addAfter')).toBe(true)
    expect(actionTarget(node, null, 'addAfter')).toEqual([1])
    expect(actionTarget(node, null, 'addBefore')).toEqual([0])
    expect(canSmartArtAction(node, null, 'promote')).toBe(false)
    expect(canSmartArtAction(node, null, 'delete')).toBe(false)
    expect(canSmartArtAction(node, at([0]), 'promote')).toBe(false)
    expect(canSmartArtAction(node, at([0, 0]), 'promote')).toBe(true)
    expect(canSmartArtAction(node, at([1]), 'demote')).toBe(true)
    expect(canSmartArtAction(node, at([0]), 'moveBefore')).toBe(false)
    expect(canSmartArtAction(node, at([0]), 'moveAfter')).toBe(true)
    expect(canSmartArtAction(node, at([0]), 'addBullet')).toBe(true)
    // Above and Below are for layouts whose levels are shapes
    expect(canSmartArtAction(node, at([0]), 'addAbove')).toBe(false)
    const chart = { ...node, smartArt: { ...node.smartArt, layout: 'organizationChart' } }
    expect(canSmartArtAction(chart, at([0]), 'addAbove')).toBe(true)
    expect(canSmartArtAction(chart, at([0, 0]), 'addBelow')).toBe(true)
    expect(canSmartArtAction(chart, at([0]), 'addAssistant')).toBe(true)
    expect(canSmartArtAction(node, at([0]), 'addAssistant')).toBe(false)
    // the answer is the edit's, which knows the assistants by their ids
    const deep = {
      ...node,
      smartArt: {
        ...node.smartArt,
        layout: 'organizationChart',
        items: [
          {
            text: '1',
            children: [
              {
                text: '2',
                children: [{ text: '3', children: [{ text: '4', children: [{ text: 'Aide' }] }] }],
              },
            ],
          },
        ],
        ids: ['a', 'b', 'c', 'd', 'e'],
        assts: ['e'],
      },
    }
    // at the deepest level an assistant takes nothing under it: no assistant, no shape below
    expect(canSmartArtAction(deep, at([0, 0, 0, 0, 0]), 'addAssistant')).toBe(false)
    expect(canSmartArtAction(deep, at([0, 0, 0, 0, 0]), 'addAfter')).toBe(true)
    expect(canSmartArtAction(deep, at([0, 0, 0, 0, 0]), 'addBelow')).toBe(false)
    expect(
      canSmartArtAction(
        { ...deep, smartArt: { ...deep.smartArt, assts: [] } },
        at([0, 0, 0, 0, 0]),
        'addAssistant',
      ),
    ).toBe(false)
    // a diagram kept to its text takes neither an assistant nor a Layout of its boxes
    const kept = { ...chart, smartArt: { ...chart.smartArt, textOnly: true as const } }
    expect(canSmartArtAction(kept, at([0]), 'addAssistant')).toBe(false)
    expect(canSmartArtBranch(kept, at([0]))).toBe(false)
    // Layout is for any box picked in an Organization Chart: a leaf and an assistant too
    expect(canSmartArtBranch(chart, at([0]))).toBe(true)
    expect(canSmartArtBranch(chart, at([0, 0]))).toBe(true)
    expect(canSmartArtBranch(chart, null)).toBe(false)
    expect(canSmartArtBranch(node, at([0]))).toBe(false)
    expect(canSmartArtAction(null, at([0]), 'addAfter')).toBe(false)
  })

  it('an edit applies the slide, keeps the diagram selected and picks the item acted on', async () => {
    const edit = vi.fn(async () => ({ slide: { nodes: [] }, sourceId: 'd', node: [2] }))
    vi.stubGlobal('window', { slidesApi: { smartArtEdit: edit } })
    const live = { current: 2, selectedIds: ['d'], setDirty: vi.fn() }
    const ctx = {
      latest: () => live,
      current: 2,
      selectedNode: node,
      smartArtPick: { sourceId: 'd', path: [1] },
      selectedIds: ['d'],
      applySlide: vi.fn(),
      setSelectedIds: vi.fn(),
      setSmartArtPick: vi.fn(),
      setDirty: vi.fn(),
    } as unknown as ActionCtx
    await smartArtNodeAction(ctx, 'addAfter')
    expect(edit).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceId: 'd',
      edit: { kind: 'node', action: 'addAfter', node: [1] },
    })
    expect(ctx.applySlide).toHaveBeenCalledWith(2, { nodes: [] })
    expect(ctx.setSelectedIds).toHaveBeenCalledWith(['d'])
    expect(ctx.setSmartArtPick).toHaveBeenCalledWith({ sourceId: 'd', path: [2] })
    // an action that does not apply sends nothing
    await smartArtNodeAction(ctx, 'moveAfter')
    expect(edit).toHaveBeenCalledTimes(1)
    // an edit sent for another slide, or after the diagram was left, moves no selection
    const picks = vi.mocked(ctx.setSelectedIds).mock.calls.length
    await smartArtEdit(ctx, 'd', { kind: 'reset' }, 0)
    expect(edit).toHaveBeenLastCalledWith({ slideIndex: 0, sourceId: 'd', edit: { kind: 'reset' } })
    expect(ctx.applySlide).toHaveBeenLastCalledWith(0, { nodes: [] })
    expect(ctx.setSelectedIds).toHaveBeenCalledTimes(picks)
    // the selection moved while an edit was in flight: asked of the live context, it is left alone
    live.selectedIds = ['other']
    await smartArtEdit(ctx, 'd', { kind: 'reset' })
    expect(ctx.setSelectedIds).toHaveBeenCalledTimes(picks)
    expect(live.setDirty).toHaveBeenCalled()
    live.selectedIds = ['d']
    // a conversion leaves no item picked
    await smartArtEdit(ctx, 'd', { kind: 'convert', to: 'shapes' })
    expect(ctx.setSmartArtPick).toHaveBeenLastCalledWith(null)
    vi.unstubAllGlobals()
  })

  it('a format pick is for the picked item only while its diagram is the one target', () => {
    const pick = { sourceId: 'd', path: [1] }
    expect(pickedSmartArtNode({ smartArtPick: pick }, ['d'])).toEqual({ smartArtNode: [1] })
    expect(pickedSmartArtNode({ smartArtPick: pick }, ['x'])).toEqual({})
    expect(pickedSmartArtNode({ smartArtPick: pick }, ['d', 'x'])).toEqual({})
    expect(pickedSmartArtNode({ smartArtPick: null }, ['d'])).toEqual({})
    const found = { d: { node } } as Record<string, { node: RenderNode }>
    const targets = (selectedIds: string[], smartArtPick: typeof pick | null) =>
      fontTargets({ selectedIds, smartArtPick, findNodeCtx: (id) => found[id] ?? null })
    expect(targets(['d'], pick)).toEqual({ sourceIds: ['d'], smartArtNode: [1] })
    expect(targets(['d'], null)).toEqual({ sourceIds: ['d'] })
    expect(targets(['d', 'x'], pick)).toEqual({ sourceIds: ['d', 'x'] })
  })

  it('Change Layout offers every gallery layout that is a real diagram, and names the current one', () => {
    const offered = changeLayoutChoices().map((d) => d.layout)
    expect(offered).toContain('process')
    for (const layout of [
      'hierarchy',
      'basicTimeline',
      'targetList',
      'basicTarget',
      'hierarchyList',
    ])
      expect(offered).toContain(layout)
    expect(offered).toHaveLength(Object.keys(REAL_DIAGRAM_LAYOUTS).length)
    expect(offered.every((layout) => isRealSmartArt(layout))).toBe(true)
    expect(galleryLayoutOf(node)).toBe('process')
  })
})

describe('the galleries of Change Colors and SmartArt Styles', () => {
  const theme = {
    lt1: 'FFFFFF',
    dk1: '000000',
    dk2: '44546A',
    accent1: '4472C4',
    accent2: 'ED7D31',
    accent3: 'A5A5A5',
  }
  const choice = (key: string) => smartArtColorChoice(key)!

  it('names every colour choice as PowerPoint does, from the parts of its name', () => {
    expect(colorChoiceLabel(choice('accent3Outline'))).toEqual({
      key: 'ribbonSmartArtColoredOutline',
      params: { n: 3 },
    })
    expect(colorChoiceLabel(choice('accent1'))).toEqual({
      key: 'ribbonSmartArtColoredFill',
      params: { n: 1 },
    })
    expect(colorChoiceLabel(choice('accent6Clear')).key).toBe('ribbonSmartArtTransparentRange')
    expect(colorChoiceLabel(choice('colorful4to5'))).toEqual({
      key: 'ribbonSmartArtColorfulRange',
      params: { a: 4, b: 5 },
    })
    expect(colorChoiceLabel(choice('dark2Fill')).key).toBe('ribbonSmartArtDark2Fill')
    expect(smartArtColorChoice('rainbow')).toBeUndefined()
    expect(Object.keys(QUICK_STYLE_LABEL)).toHaveLength(14)
    expect(smartArtQuickStyle('brickScene')?.title).toBe('Brick Scene')
  })

  it('pictures a choice on four nodes in the colours of the document\u2019s theme', () => {
    const fills = (key: string) => colorChoiceSwatches(choice(key), theme).map((s) => s.fill)
    expect(fills('accent2')).toEqual(Array(4).fill('#ED7D31'))
    expect(colorChoiceSwatches(choice('accent2Outline'), theme)[0]).toEqual({
      fill: '#FFFFFF',
      stroke: '#be6427',
    })
    expect(fills('colorful').slice(0, 2)).toEqual(['#ED7D31', '#A5A5A5'])
    const range = fills('accent1Range')
    expect(new Set(range).size).toBe(4)
    const loop = fills('accent1Loop')
    expect(loop[1]).toBe(loop[3])
    expect(colorChoiceSwatches(choice('accent1Clear'), theme).map((s) => s.opacity)).toEqual([
      0.9,
      expect.closeTo(0.733, 2),
      expect.closeTo(0.567, 2),
      expect.closeTo(0.4, 2),
    ])
    expect(fills('dark1Outline')).toEqual(Array(4).fill('#FFFFFF'))
    // a theme that names no colours still gives a picture
    expect(colorChoiceSwatches(choice('colorful2to3'), {})).toHaveLength(4)
  })
})

describe('a real diagram is one object', () => {
  const dbl = { editable: false, insideGroup: false, canEnterGroup: true, canPlayMedia: false }

  it('double-click edits its text and never enters it; a plain group is entered as before', () => {
    expect(dblClickActionFor(diagram(), { ...dbl, canEditSmartArt: true })).toEqual({
      kind: 'editSmartArt',
    })
    expect(dblClickActionFor(diagram(), dbl)).toBeNull()
    expect(dblClickActionFor(group(), { ...dbl, canEditSmartArt: true })).toEqual({
      kind: 'enterGroup',
    })
  })

  it('Tab walks past it, and a format pick finds no member in it', () => {
    expect(tabStops([group(), diagram()])).toEqual([
      { id: 'g' },
      { id: 'a', groupId: 'g' },
      { id: 'b', groupId: 'g' },
      { id: 'd' },
    ])
    const nodes: Record<string, RenderNode> = { g: group(), d: diagram() }
    const pick = (ids: string[]) =>
      selectionNodes(
        {
          selectedIds: ids,
          findNodeCtx: (id: string) => (nodes[id] ? { node: nodes[id]! } : null),
        },
        () => true,
      ).map((p) => p.sourceId)
    expect(pick(['g'])).toEqual(['a', 'b'])
    expect(pick(['d'])).toEqual([])
  })

  it('the layouts written as real diagrams, and their previews are the diagrams', () => {
    for (const layout of [
      'list',
      'process',
      'cycle',
      'matrix',
      'venn',
      'pyramid',
      'verticalBlockList',
      'horizontalBulletList',
      'verticalChevronList',
      'chevronList',
      'continuousBlockProcess',
      'pyramidList',
      'hierarchy',
      'basicTimeline',
      'targetList',
      'basicTarget',
      'hierarchyList',
      'radialList',
      'verticalPictureAccentList',
      'continuousPictureList',
      'bendingPictureAccentList',
    ] as const) {
      expect(isRealSmartArt(layout), layout).toBe(true)
      expect(insertedStatusKey(layout)).toBe('appStatusDiagramInserted')
      expect(smartArtPreviewShapes(layout).every((s) => s.d.length > 0)).toBe(true)
    }
    // an arrow under three dots, the names not drawn; half circles with a light outline, each
    // beside a light panel; three rings and two lines to each name; a box over three joined
    // to it; three columns of a box over two
    const strokes = (layout: Parameters<typeof smartArtPreviewShapes>[0]) =>
      smartArtPreviewShapes(layout).map((s) =>
        s.color === 'none' ? 'line' : s.stroke ? 'edged' : 'plain',
      )
    expect(smartArtPreviewShapes('basicTimeline').map((s) => s.alpha ?? 1)).toEqual([0.4, 1, 1, 1])
    expect(strokes('targetList')).toEqual(Array(3).fill(['edged', 'edged']).flat())
    expect(smartArtPreviewShapes('targetList')[0]!.d).toMatch(/^M\d+,0 A/)
    expect(strokes('basicTarget')).toEqual([...Array(3).fill('edged'), ...Array(6).fill('line')])
    expect(strokes('hierarchy').filter((k) => k === 'plain')).toHaveLength(4)
    expect(strokes('hierarchy').filter((k) => k === 'line').length).toBeGreaterThan(0)
    expect(strokes('hierarchyList').filter((k) => k === 'plain')).toHaveLength(3)
    expect(strokes('hierarchyList').filter((k) => k === 'edged')).toHaveLength(6)
    // one line for each box under another, bent on its way: three, and six that bend once
    const bends = (layout: Parameters<typeof smartArtPreviewShapes>[0]) =>
      smartArtPreviewShapes(layout)
        .filter((s) => s.color === 'none')
        .map((s) => s.d.split('L').length - 1)
    expect(bends('hierarchy').sort()).toEqual([1, 3, 3])
    expect(bends('hierarchyList')).toEqual(Array(6).fill(2))
    // a ring of four nodes, each followed by a lighter arrow turned toward the next
    const ring = smartArtPreviewShapes('cycle')
    expect(ring.map((s) => s.alpha ?? 1)).toEqual([1, 0.6, 1, 0.6, 1, 0.6, 1, 0.6])
    expect(ring.filter((s) => s.rot).map((s) => Math.round(s.rot!.deg))).toEqual([
      45, 135, 225, 315,
    ])
    // chevrons turned to point down, each beside a light box with an outline; a paler box under
    // each heading; a paler arrow behind three blocks; a triangle under three light boxes
    const down = smartArtPreviewShapes('verticalChevronList')
    expect(down.map((s) => s.rot?.deg ?? 0)).toEqual([90, 0, 90, 0, 90, 0])
    expect(down.map((s) => !!s.stroke)).toEqual([false, true, false, true, false, true])
    expect(smartArtPreviewShapes('horizontalBulletList').map((s) => s.alpha ?? 1)).toEqual([
      1, 0.4, 1, 0.4, 1, 0.4,
    ])
    expect(smartArtPreviewShapes('continuousBlockProcess').map((s) => s.alpha ?? 1)).toEqual([
      0.4, 1, 1, 1,
    ])
    expect(smartArtPreviewShapes('pyramidList').map((s) => !!s.stroke)).toEqual([
      false,
      true,
      true,
      true,
    ])
    // a paler diamond behind four quarters; three boxes one under another
    expect(smartArtPreviewShapes('matrix').map((s) => s.alpha ?? 1)).toEqual([0.4, 1, 1, 1, 1])
    // three circles that show each other through; three levels, the top one coming to a point
    expect(smartArtPreviewShapes('venn').map((s) => s.alpha)).toEqual([0.5, 0.5, 0.5])
    const levels = smartArtPreviewShapes('pyramid')
    expect(levels).toHaveLength(3)
    expect(levels[0]!.d).toMatch(/^M0,(\d+) L(\d+),0 L\2,0 /)
    const list = smartArtPreviewShapes('list')
    expect(list).toHaveLength(3)
    expect(list.map((s) => s.y)).toEqual([...list.map((s) => s.y)].sort((a, b) => a - b))
    // four steps with three lighter arrows between them, left to right
    const shapes = smartArtPreviewShapes('process')
    expect(shapes.map((s) => s.alpha ?? 1)).toEqual([1, 0.6, 1, 0.6, 1, 0.6, 1])
    expect(shapes.every((s) => s.d.length > 0)).toBe(true)
    expect(shapes.map((s) => s.x)).toEqual([...shapes.map((s) => s.x)].sort((a, b) => a - b))
  })
})

describe('a real diagram in the exports', () => {
  it('SVG export draws its steps, arrows and text like any group', async () => {
    const opened = await openPptx(await createBlankPptx())
    addDiagram(opened, 0, {
      layout: 'basicProcess',
      // words short enough that the fonts this test lacks do not decide where a line breaks
      items: ['One', 'Two', 'Six'],
      offset: { x: 914400, y: 914400, cx: 6096000, cy: 1828800 },
    })
    const { deck } = await openPptx(await savePptx(opened))
    const slide = buildRenderSlide(deck.slides[0]!, deck.size, { fitWidthPx: 1280 })
    const { svg } = await renderSlideToSvg(slide, new Map())
    for (const word of ['One', 'Two', 'Six']) expect(svg).toContain(`>${word}<`)
    // three filled steps and the two arrows between them
    expect(svg.match(/<rect [^>]*rx="[\d.]+"[^>]*fill="#[0-9A-F]{6}"/g)).toHaveLength(3)
    expect(svg.match(/<polygon [^>]*fill="#[0-9A-F]{6}"/g)).toHaveLength(2)
  })
})
