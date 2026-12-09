import { en as appEn } from '../src/renderer/i18n/app/en'
import { en as panesEn } from '../src/renderer/i18n/panes/en'
import { en as ribbonEn } from '../src/renderer/i18n/ribbon/en'
import { beforeEach, describe, expect, it, vi } from 'vitest'
import { buildCtxItems } from '../src/renderer/context-menu-items'
import * as slideActions from '../src/renderer/slide-actions'
import * as showActions from '../src/renderer/show-actions'
import * as arrangeActions from '../src/renderer/arrange-actions'
import * as pictureEditActions from '../src/renderer/picture-edit-actions'
import * as pictureFormatActions from '../src/renderer/picture-format-actions'
import * as styleActions from '../src/renderer/style-actions'
import { defaultShapeStyle } from '../src/renderer/default-shape'
import { t } from '../src/renderer/i18n/locale'
import type { ActionCtx } from '../src/renderer/action-context'
import type { CtxItem } from '../src/renderer/components/ContextMenu'

vi.mock('../src/renderer/konva-adapter', () => ({
  isEditableText: (n: { type: string }) => n.type === 'shape' || n.type === 'text',
}))
vi.mock('../src/renderer/clipboard-actions', () => ({}))
vi.mock('../src/renderer/slide-actions', () => ({
  addSlide: vi.fn(),
  addSlideAt: vi.fn(),
  duplicateSlides: vi.fn(),
  deleteSlides: vi.fn(),
}))
vi.mock('../src/renderer/show-actions', () => ({
  setSlidesHidden: vi.fn(),
  startSlideShow: vi.fn(),
}))
vi.mock('../src/renderer/arrange-actions', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../src/renderer/arrange-actions')>()),
  reorderSelected: vi.fn(),
  groupSelected: vi.fn(),
  ungroupSelected: vi.fn(),
  regroupSelected: vi.fn(),
}))
vi.mock('../src/renderer/insert-actions', () => ({}))
vi.mock('../src/renderer/picture-edit-actions', () => ({
  replacePicture: vi.fn(),
  canSaveAsPicture: vi.fn(
    (ctx: { slide?: unknown; enteredGroupId?: string | null }, ids: string[]) =>
      !!ctx.slide && ids.length > 0 && !ctx.enteredGroupId,
  ),
  saveSelectionAsPicture: vi.fn(),
}))
vi.mock('../src/renderer/picture-format-actions', () => ({
  replacePictureFromClipboard: vi.fn(),
  runCropCommand: vi.fn(),
}))
vi.mock('../src/renderer/table-actions', () => ({}))
vi.mock('../src/renderer/style-actions', () => ({
  onEditChart: vi.fn(),
  openChartDataDialog: vi.fn(),
}))

const layouts = [
  { path: 'ppt/slideLayouts/slideLayout1.xml', name: 'Title Slide', layoutType: 'title' },
  { path: 'builtin:blank', name: 'Blank', layoutType: 'blank' },
]

const shape = {
  type: 'shape',
  sourceId: 's1',
  fill: { kind: 'solid', color: '#112233' },
  stroke: { color: '445566', widthPt: 2 },
}
const picture = { type: 'picture', sourceId: 'p1' }
const connector = { type: 'shape', sourceId: 'c1', line: { points: [] }, fill: { kind: 'none' } }

function makeCtx(over: Partial<Record<keyof ActionCtx, unknown>>) {
  return {
    slides: [{}, {}],
    sections: [],
    selectedIds: [],
    selectedSlides: [],
    ungroupedSets: [],
    slide: { partPath: 'ppt/slides/slide2.xml', nodes: [shape, picture, connector] },
    current: 1,
    hasClipboard: false,
    canPasteSlide: false,
    layouts,
    showRuler: false,
    showGrid: true,
    showGuides: false,
    smartGuides: true,
    snapToGrid: false,
    toggleRuler: vi.fn(),
    toggleGrid: vi.fn(),
    toggleGuides: vi.fn(),
    setCurrent: vi.fn(),
    setSelectedSlides: vi.fn(),
    openBgFormat: vi.fn(),
    openFormat: vi.fn(),
    newComment: vi.fn(),
    startEdit: vi.fn(),
    openChangeShape: vi.fn(),
    findNodeCtx: () => null,
    ...over,
  } as unknown as ActionCtx
}

const labels = (items: Array<CtxItem | null>) => items.map((i) => i?.label ?? '|')
const find = (items: Array<CtxItem | null>, label: string) => items.find((i) => i?.label === label)

describe('canvas context menu (PowerPoint order)', () => {
  beforeEach(() => vi.clearAllMocks())

  it('lists clipboard, slide commands, hide, view toggles and zoom, background, show and comment', () => {
    const ctx = makeCtx({ ctxMenu: { kind: 'canvas', x: 0, y: 0 } })
    const items = buildCtxItems(ctx)
    expect(labels(items)).toEqual([
      t('appCtxCut'),
      t('appCtxCopy'),
      t('appCtxPaste'),
      t('ribbonPasteSpecial'),
      '|',
      t('appCtxNewSlide'),
      t('appCtxDuplicateSlide'),
      t('appCtxDeleteSlide'),
      '|',
      t('appCtxHideSlide'),
      '|',
      t('ribbonRuler'),
      t('appCtxGridAndGuides'),
      t('appCtxZoomDlg'),
      '|',
      t('appCtxFormatBackground'),
      '|',
      t('ribbonTabSlideShow'),
      '|',
      t('ribbonNewComment'),
    ])
    expect(find(items, t('appCtxCut'))?.disabled).toBe(true)
    expect(find(items, t('appCtxCopy'))?.disabled).toBe(true)
    expect(find(items, t('ribbonPasteSpecial'))?.disabled).toBe(true)
  })

  it('view toggles reflect the ribbon state and flip it; Guides and Gridlines sit under Grid and Guides', () => {
    const ctx = makeCtx({ ctxMenu: { kind: 'canvas', x: 0, y: 0 } })
    const items = buildCtxItems(ctx)
    expect(find(items, t('ribbonRuler'))?.checked).toBe(false)
    const grid = find(items, t('appCtxGridAndGuides'))!.sub!
    expect(labels(grid)).toEqual([
      t('appCtxAddVGuide'),
      t('appCtxAddHGuide'),
      t('appCtxDeleteGuide'),
      '|',
      t('appCtxSmartGuides'),
      t('ribbonGuides'),
      t('ribbonGridlines'),
      '|',
      t('appCtxSnapToGrid'),
      '|',
      t('appCtxGridOptions'),
    ])
    // Delete is for the guide the menu was opened on
    expect(find(grid, t('appCtxDeleteGuide'))?.disabled).toBe(true)
    expect(find(grid, t('appCtxSmartGuides'))?.checked).toBe(true)
    expect(find(grid, t('appCtxSnapToGrid'))?.checked).toBe(false)
    expect(find(grid, t('ribbonGridlines'))?.checked).toBe(true)
  })

  it("a guide's own menu is the two adds, Color and Delete, as PowerPoint's", () => {
    const run = vi.fn()
    const items = buildCtxItems(makeCtx({ ctxMenu: { kind: 'canvas', x: 0, y: 0, guide: 2 } }), run)
    expect(items.map((item) => item?.label)).toEqual([
      t('appCtxAddVGuide'),
      t('appCtxAddHGuide'),
      t('appCtxGuideColor'),
      t('appCtxDeleteGuide'),
    ])
    expect([
      appEn.appCtxAddVGuide,
      appEn.appCtxAddHGuide,
      appEn.appCtxGuideColor,
      appEn.appCtxDeleteGuide,
    ]).toEqual(['Add Vertical Guide', 'Add Horizontal Guide', 'Color', 'Delete'])
    items[0]!.onClick?.()
    expect(run).toHaveBeenLastCalledWith('add-guide', 'v')
    items[1]!.onClick?.()
    expect(run).toHaveBeenLastCalledWith('add-guide', 'h')
    const swatches = items[2]!.sub![0]!
    expect(swatches.swatches!.slice(0, 3)).toEqual(['#A4A3A4', '#F26B43', '#FBAE40'])
    expect(swatches.swatches!.every((c) => /^#[0-9A-F]{6}$/.test(c))).toBe(true)
    swatches.onSwatch?.('#FF0000')
    expect(run).toHaveBeenLastCalledWith('guide-color', '2:#FF0000')
    items[3]!.onClick?.()
    expect(run).toHaveBeenLastCalledWith('delete-guide', '2')
  })

  it('the Grid and Guides rows of the slide menu run the shared commands; Delete waits for a guide', () => {
    const run = vi.fn()
    const grid = find(
      buildCtxItems(makeCtx({ ctxMenu: { kind: 'canvas', x: 0, y: 0 } }), run),
      t('appCtxGridAndGuides'),
    )!.sub!
    expect(find(grid, t('appCtxDeleteGuide'))!.disabled).toBe(true)
    find(grid, t('appCtxAddVGuide'))?.onClick?.()
    expect(run).toHaveBeenLastCalledWith('add-guide', 'v')
    find(grid, t('appCtxAddHGuide'))?.onClick?.()
    expect(run).toHaveBeenLastCalledWith('add-guide', 'h')
    for (const [label, cmd] of [
      [t('appCtxSmartGuides'), 'toggle-smart-guides'],
      [t('ribbonGuides'), 'toggle-guides'],
      [t('ribbonGridlines'), 'toggle-gridlines'],
      [t('appCtxSnapToGrid'), 'toggle-snap-to-grid'],
      [t('appCtxGridOptions'), 'grid-options'],
    ] as const) {
      find(grid, label)?.onClick?.()
      expect(run).toHaveBeenLastCalledWith(cmd)
    }
  })

  it('Paste Special and Zoom run their commands; the slide commands act on the current slide', () => {
    const run = vi.fn()
    const ctx = makeCtx({ ctxMenu: { kind: 'canvas', x: 0, y: 0 }, hasClipboard: true })
    const items = buildCtxItems(ctx, run)
    find(items, t('ribbonPasteSpecial'))?.onClick?.()
    find(items, t('appCtxZoomDlg'))?.onClick?.()
    expect(run.mock.calls).toEqual([['paste-special'], ['zoom-dialog']])
    find(items, t('appCtxDuplicateSlide'))?.onClick?.()
    expect(slideActions.duplicateSlides).toHaveBeenCalledWith(ctx, [1])
    find(items, t('appCtxDeleteSlide'))?.onClick?.()
    expect(slideActions.deleteSlides).toHaveBeenCalledWith(ctx, [1])
    find(items, t('appCtxHideSlide'))?.onClick?.()
    expect(showActions.setSlidesHidden).toHaveBeenCalledWith(ctx, [1], true)
    find(items, t('ribbonTabSlideShow'))?.onClick?.()
    expect(showActions.startSlideShow).toHaveBeenCalledWith(ctx, false)
  })

  it('New Comment opens the comments composer', () => {
    const ctx = makeCtx({ ctxMenu: { kind: 'canvas', x: 0, y: 0 } })
    find(buildCtxItems(ctx), t('ribbonNewComment'))?.onClick?.()
    expect(ctx.newComment).toHaveBeenCalled()
  })
})

describe('thumbnail context menu (PowerPoint order)', () => {
  beforeEach(() => vi.clearAllMocks())

  it('orders clipboard and Select All, slide ops with Add Section, background, hide, zoom and show, comment', () => {
    const ctx = makeCtx({ ctxMenu: { kind: 'thumb', x: 0, y: 0, index: 0 } })
    expect(labels(buildCtxItems(ctx))).toEqual([
      t('appCtxCut'),
      t('appCtxCopy'),
      t('appCtxPaste'),
      t('appCtxSelectAll'),
      '|',
      t('appCtxNewSlide'),
      t('appCtxDuplicateSlide'),
      t('appCtxDeleteSlide'),
      t('ribbonAddSection'),
      '|',
      t('appCtxFormatBackground'),
      '|',
      t('appCtxHideSlide'),
      '|',
      t('appCtxZoomDlg'),
      t('ribbonTabSlideShow'),
      '|',
      t('ribbonNewComment'),
    ])
  })

  it('New Slide lands after the last selected slide with that slide as its source', () => {
    const ctx = makeCtx({
      ctxMenu: { kind: 'thumb', x: 0, y: 0, index: 0 },
      selectedSlides: [0, 1],
    })
    find(buildCtxItems(ctx), t('appCtxNewSlide'))?.onClick?.()
    expect(slideActions.addSlideAt).toHaveBeenCalledWith(ctx, 2)
  })

  it('Select All takes every slide; Slide Show and the comment act on the clicked slide', () => {
    const run = vi.fn()
    const ctx = makeCtx({ ctxMenu: { kind: 'thumb', x: 0, y: 0, index: 0 } })
    const items = buildCtxItems(ctx, run)
    find(items, t('appCtxSelectAll'))?.onClick?.()
    expect(ctx.setSelectedSlides).toHaveBeenCalledWith([0, 1])
    find(items, t('appCtxZoomDlg'))?.onClick?.()
    expect(run).toHaveBeenCalledWith('zoom-dialog')
    find(items, t('ribbonTabSlideShow'))?.onClick?.()
    expect(showActions.startSlideShow).toHaveBeenCalledWith(
      expect.objectContaining({ current: 0 }),
      false,
    )
    find(items, t('ribbonNewComment'))?.onClick?.()
    expect(ctx.setCurrent).toHaveBeenCalledWith(0)
    expect(ctx.newComment).toHaveBeenCalled()
  })
})

describe('shape context menu (PowerPoint order)', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    localStorage.clear()
  })

  const shapeCtx = (over: Parameters<typeof makeCtx>[0] = {}) =>
    makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 's1' },
      selectedIds: ['s1'],
      ...over,
    })

  it('follows PowerPoint: clipboard, edit, arrange, link, save, format, comment', () => {
    expect(labels(buildCtxItems(shapeCtx()))).toEqual([
      t('appCtxCut'),
      t('appCtxCopy'),
      t('appCtxPaste'),
      '|',
      t('appCtxEditText'),
      t('appCtxEditPoints'),
      '|',
      t('ribbonReorderObjects'),
      t('ribbonReorderOverlapping'),
      '|',
      t('appCtxGroup'),
      t('appCtxBringToFront'),
      t('appCtxSendToBack'),
      t('appCtxLock'),
      '|',
      t('appCtxHyperlink'),
      '|',
      t('appCtxSaveAsPicture'),
      '|',
      t('appCtxTranslate'),
      '|',
      t('appCtxViewAltText'),
      t('appCtxSetDefaultShape'),
      t('appCtxSizePosition'),
      t('appCtxFormatTyped', { type: t('paneFormatShape') }),
      '|',
      t('ribbonActionSettingsDots'),
      '|',
      t('ribbonNewComment'),
    ])
  })

  it('a text box offers its own default style in place of the shape one', () => {
    const textBox = { type: 'text', txBox: true, sourceId: 't1', fill: { kind: 'none' } }
    const l = labels(
      buildCtxItems(
        makeCtx({
          slide: { partPath: 'ppt/slides/slide2.xml', nodes: [shape, textBox] },
          ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 't1' },
          selectedIds: ['t1'],
        }),
      ),
    )
    const at = l.indexOf(t('appCtxViewAltText'))
    expect(l.slice(at, at + 3)).toEqual([
      t('appCtxViewAltText'),
      t('appCtxSetDefaultTextBox'),
      t('appCtxSizePosition'),
    ])
    expect(l).not.toContain(t('appCtxSetDefaultShape'))
  })

  it('leaves out what PowerPoint keeps on the ribbon: delete, change shape, rotate, align', () => {
    const items = buildCtxItems(shapeCtx())
    for (const key of [
      'appCtxDelete',
      'appCtxChangeShape',
      'appCtxRotate',
      'ribbonAlignMenu',
    ] as const)
      expect(find(items, t(key))).toBeUndefined()
  })

  it('a multi-selection leaves no doubled separator where the single-only rows were', () => {
    const l = labels(
      buildCtxItems(
        makeCtx({
          ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 's1' },
          selectedIds: ['s1', 'p1'],
        }),
      ),
    )
    expect(l.some((label, i) => label === '|' && l[i - 1] === '|')).toBe(false)
  })

  it('a real diagram offers Edit Text for its items and cannot be ungrouped', () => {
    const diagram = {
      type: 'group',
      sourceId: 's1',
      children: [],
      smartArt: { layout: 'basicProcess', items: [{ text: 'One' }] },
    }
    const openSmartArtText = vi.fn()
    const menu = (node: object) =>
      buildCtxItems(
        shapeCtx({
          openSmartArtText,
          slide: { partPath: 'ppt/slides/slide2.xml', nodes: [node] },
        }),
      )
    const items = menu(diagram)
    find(items, t('appCtxEditText'))!.onClick?.()
    expect(openSmartArtText).toHaveBeenCalledWith('s1')
    const ungroup = (list: ReturnType<typeof menu>) =>
      find(list, t('appCtxGroup'))!.sub!.find((i) => i?.label === t('appCtxUngroup'))!
    expect(ungroup(items).disabled).toBe(true)
    // a plain group has no text of its own to edit, and comes apart
    const plain = menu({ type: 'group', sourceId: 's1', children: [] })
    expect(find(plain, t('appCtxEditText'))).toBeUndefined()
    expect(ungroup(plain).disabled).toBe(false)
    expect(find(menu({ ...diagram, locked: true }), t('appCtxEditText'))!.disabled).toBe(true)
  })

  it('Lock becomes Unlock on a locked object, and both run the lock command', () => {
    const run = vi.fn()
    const free = find(buildCtxItems(shapeCtx(), run), t('appCtxLock'))!
    free.onClick?.()
    expect(run).toHaveBeenLastCalledWith('toggle-lock')
    const locked = shapeCtx({
      slide: { partPath: 'ppt/slides/slide2.xml', nodes: [{ ...shape, locked: true }] },
    })
    const items = buildCtxItems(locked, run)
    expect(find(items, t('appCtxLock'))).toBeUndefined()
    expect(find(items, t('appCtxUnlock'))).toBeTruthy()
  })

  // PowerPoint's menu on a locked shape: the rows of an unlocked one, Unlock for Lock, and
  // Edit Points greyed
  it('a locked shape has the same rows with Unlock for Lock, Format Shape… included', () => {
    // a plain rectangle: one Edit Points can open
    const rect = { ...shape, box: { x: 0, y: 0, w: 100, h: 50, rotationDeg: 0 } }
    const menu = (node: object) =>
      buildCtxItems(shapeCtx({ slide: { partPath: 'ppt/slides/slide2.xml', nodes: [node] } }))
    const free = menu(rect)
    const held = menu({ ...rect, locked: true })
    expect(labels(held)).toEqual(
      labels(free).map((label) => (label === t('appCtxLock') ? t('appCtxUnlock') : label)),
    )
    expect(labels(held)).toContain(t('appCtxFormatTyped', { type: t('paneFormatShape') }))
    expect(find(free, t('appCtxEditPoints'))!.disabled).toBe(false)
    expect(find(held, t('appCtxEditPoints'))!.disabled).toBe(true)
    expect(find(held, t('appCtxGroup'))!.disabled).toBe(true)
  })

  it('a locked and an unlocked object together show Lock and Unlock, and Format Object…', () => {
    const run = vi.fn()
    const mixed = shapeCtx({
      selectedIds: ['s1', 'p1'],
      slide: {
        partPath: 'ppt/slides/slide2.xml',
        nodes: [{ ...shape, locked: true }, picture, connector],
      },
    })
    const items = buildCtxItems(mixed, run)
    const l = labels(items)
    expect(l.slice(l.indexOf(t('appCtxSendToBack')) + 1).slice(0, 3)).toEqual([
      t('appCtxLock'),
      t('appCtxUnlock'),
      '|',
    ])
    expect(l).toContain(t('appCtxFormatTyped', { type: t('ribbonObject') }))
    expect(appEn.appCtxFormatTyped.replace('{type}', ribbonEn.ribbonObject)).toBe('Format Object…')
    expect(l).not.toContain(t('appCtxFormatTyped', { type: t('paneFormatShape') }))
    find(items, t('appCtxLock'))!.onClick?.()
    expect(run).toHaveBeenLastCalledWith('toggle-lock', 'lock')
    find(items, t('appCtxUnlock'))!.onClick?.()
    expect(run).toHaveBeenLastCalledWith('toggle-lock', 'unlock')
    // two unlocked objects keep the one row and the name of the object clicked
    const both = labels(buildCtxItems(shapeCtx({ selectedIds: ['s1', 'p1'] }), run))
    expect(both).toContain(t('appCtxLock'))
    expect(both).not.toContain(t('appCtxUnlock'))
    expect(both).toContain(t('appCtxFormatTyped', { type: t('paneFormatShape') }))
  })

  it('Reorder Objects needs two objects, Reorder Overlapping Objects one that overlaps another', () => {
    const at = (x: number) => ({ x, y: 0, w: 100, h: 100 })
    const apart = shapeCtx({
      slide: {
        nodes: [
          { ...shape, box: at(0) },
          { ...picture, box: at(500) },
        ],
      },
    })
    const run = vi.fn()
    const items = buildCtxItems(apart, run)
    expect(find(items, t('ribbonReorderObjects'))?.disabled).toBe(false)
    expect(find(items, t('ribbonReorderOverlapping'))?.disabled).toBe(true)
    find(items, t('ribbonReorderObjects'))?.onClick?.()
    expect(run).toHaveBeenLastCalledWith('reorder-objects')
    const stacked = shapeCtx({
      slide: {
        nodes: [
          { ...shape, box: at(0) },
          { ...picture, box: at(50) },
        ],
      },
    })
    expect(find(buildCtxItems(stacked), t('ribbonReorderOverlapping'))?.disabled).toBe(false)
    const alone = shapeCtx({ slide: { nodes: [shape] } })
    expect(find(buildCtxItems(alone), t('ribbonReorderObjects'))?.disabled).toBe(true)
  })

  it('z-order lives in two flyouts', () => {
    const items = buildCtxItems(shapeCtx())
    const front = find(items, t('appCtxBringToFront'))!
    const back = find(items, t('appCtxSendToBack'))!
    expect(labels(front.sub!)).toEqual([t('appCtxBringToFront'), t('appCtxBringForward')])
    expect(labels(back.sub!)).toEqual([t('appCtxSendToBack'), t('appCtxSendBackward')])
    front.sub![1]?.onClick?.()
    expect(arrangeActions.reorderSelected).toHaveBeenCalledWith(expect.anything(), 's1', 'forward')
    back.sub![0]?.onClick?.()
    expect(arrangeActions.reorderSelected).toHaveBeenCalledWith(expect.anything(), 's1', 'back')
  })

  it('Group flyout enables Group for a multi-selection and Ungroup for a group', () => {
    const single = find(buildCtxItems(shapeCtx()), t('appCtxGroup'))!
    expect(single.disabled).toBe(true)
    expect(single.sub!.map((i) => i?.disabled)).toEqual([true, true, undefined, true])
    const multi = find(
      buildCtxItems(
        makeCtx({
          ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 's1' },
          selectedIds: ['s1', 'p1'],
        }),
      ),
      t('appCtxGroup'),
    )!
    expect(multi.disabled).toBe(false)
    expect(multi.sub![0]?.disabled).toBe(false)
    multi.sub![0]?.onClick?.()
    expect(arrangeActions.groupSelected).toHaveBeenCalled()
    const grouped = find(
      buildCtxItems(
        makeCtx({
          ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 'g1' },
          selectedIds: ['g1'],
          slide: { nodes: [{ type: 'group', sourceId: 'g1', children: [] }] },
        }),
      ),
      t('appCtxGroup'),
    )!
    expect(grouped.sub![3]?.disabled).toBe(false)
    grouped.sub![3]?.onClick?.()
    expect(arrangeActions.ungroupSelected).toHaveBeenCalled()
  })

  it('Regroup is offered only when a selected element remembers an ungrouped set', () => {
    const remembered = makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 's1' },
      selectedIds: ['s1'],
      ungroupedSets: [{ slidePath: 'ppt/slides/slide2.xml', sourceIds: ['s1', 'p1'] }],
    })
    const group = find(buildCtxItems(remembered), t('appCtxGroup'))!
    expect(group.disabled).toBe(false)
    expect(labels(group.sub!)).toEqual([
      t('appCtxGroup'),
      t('appCtxRegroup'),
      '|',
      t('appCtxUngroup'),
    ])
    expect(group.sub![1]?.hint).toBeUndefined()
    expect(group.sub![1]?.disabled).toBe(false)
    group.sub![1]?.onClick?.()
    expect(arrangeActions.regroupSelected).toHaveBeenCalled()
    const otherSlide = find(
      buildCtxItems(
        makeCtx({
          ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 's1' },
          selectedIds: ['s1'],
          ungroupedSets: [{ slidePath: 'ppt/slides/slide1.xml', sourceIds: ['s1', 'p1'] }],
        }),
      ),
      t('appCtxGroup'),
    )!
    expect(otherSlide.sub![1]?.disabled).toBe(true)
  })

  it('multi-selection hides single-only entries and disables z-order', () => {
    const items = buildCtxItems(
      makeCtx({
        ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 's1' },
        selectedIds: ['s1', 'p1'],
      }),
    )
    expect(find(items, t('appCtxHyperlink'))).toBeUndefined()
    expect(find(items, t('appCtxSizePosition'))).toBeUndefined()
    expect(find(items, t('appCtxSetDefaultShape'))).toBeUndefined()
    expect(find(items, t('appCtxBringToFront'))?.disabled).toBe(true)
  })

  it('Save as Picture saves the whole selection, or the clicked element when nothing is selected', () => {
    const multi = makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 's1' },
      selectedIds: ['s1', 'p1'],
    })
    const item = find(buildCtxItems(multi), t('appCtxSaveAsPicture'))!
    expect(item.disabled).toBe(false)
    item.onClick?.()
    expect(pictureEditActions.saveSelectionAsPicture).toHaveBeenCalledWith(multi, ['s1', 'p1'])
    const unselected = makeCtx({ ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 'p1' } })
    find(buildCtxItems(unselected), t('appCtxSaveAsPicture'))?.onClick?.()
    expect(pictureEditActions.saveSelectionAsPicture).toHaveBeenLastCalledWith(unselected, ['p1'])
  })

  it('Save as Picture is disabled inside an entered group and absent from the table menu', () => {
    const entered = makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 's1' },
      selectedIds: ['s1'],
      enteredGroupId: 'g1',
    })
    expect(find(buildCtxItems(entered), t('appCtxSaveAsPicture'))?.disabled).toBe(true)
    const table = makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 't1', cell: { row: 0, col: 0 } },
      selectedIds: ['t1'],
      slide: { nodes: [{ type: 'table', sourceId: 't1', cells: [], rows: [], cols: [] }] },
    })
    expect(find(buildCtxItems(table), t('appCtxSaveAsPicture'))).toBeUndefined()
  })

  it("a table cell has PowerPoint's rows in its order, with Insert, Delete and Select as submenus", () => {
    const run = vi.fn()
    const ctx = makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 't1', cell: { row: 0, col: 0 } },
      selectedIds: ['t1'],
      tableRange: { sourceId: 't1', anchor: { row: 0, col: 0 }, focus: { row: 0, col: 0 } },
      slide: { nodes: [{ type: 'table', sourceId: 't1', cells: [], rows: [], cols: [] }] },
    })
    const items = buildCtxItems(ctx, run)
    expect(labels(items)).toEqual([
      t('appCtxCut'),
      t('appCtxCopy'),
      t('appCtxPaste'),
      '|',
      t('appCtxFontDlg'),
      t('appCtxParagraphDlg'),
      '|',
      t('ribbonInsert'),
      t('appCtxDelete'),
      t('ribbonTblSelect'),
      '|',
      t('ribbonTblMergeCells'),
      `${t('ribbonTblSplitCells')}…`,
      '|',
      t('appCtxFormatTyped', { type: t('paneFormatShape') }),
      '|',
      t('appCtxLock'),
      '|',
      t('ribbonNewComment'),
    ])
    const sub = (label: string) => labels(find(items, label)!.sub ?? [])
    expect(sub(t('ribbonInsert'))).toEqual([
      t('appCtxInsertColsLeft'),
      t('appCtxInsertColsRight'),
      t('appCtxInsertRowsAbove'),
      t('appCtxInsertRowsBelow'),
    ])
    expect(sub(t('appCtxDelete'))).toEqual([
      t('ribbonTblDeleteCols'),
      t('ribbonTblDeleteRows'),
      '|',
      t('ribbonTblDeleteTable'),
    ])
    expect(sub(t('ribbonTblSelect'))).toEqual([
      t('ribbonTblSelectTable'),
      '|',
      t('ribbonTblSelectColumn'),
      t('ribbonTblSelectRow'),
    ])
    find(find(items, t('ribbonTblSelect'))!.sub!, t('ribbonTblSelectColumn'))!.onClick!()
    expect(run).toHaveBeenLastCalledWith('table-select', 'cols')
    find(find(items, t('appCtxDelete'))!.sub!, t('ribbonTblDeleteTable'))!.onClick!()
    expect(run).toHaveBeenLastCalledWith('table-delete')
    find(items, t('appCtxFontDlg'))!.onClick!()
    expect(run).toHaveBeenLastCalledWith('font-dialog')
  })

  it("a selected table has PowerPoint's rows in its order: save and translate ahead of the arrange block", () => {
    const run = vi.fn()
    const ctx = makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 't1' },
      selectedIds: ['t1'],
      slide: { nodes: [{ type: 'table', sourceId: 't1', cells: [], rows: [], cols: [] }] },
    })
    const items = buildCtxItems(ctx, run)
    const names = labels(items)
    // the Format row keeps whatever name the menu gives it; its place is what matters here
    expect(names).toEqual([
      t('appCtxCut'),
      t('appCtxCopy'),
      t('appCtxPaste'),
      '|',
      t('appCtxSaveAsPicture'),
      '|',
      t('appCtxTranslate'),
      '|',
      t('appCtxBringToFront'),
      t('appCtxSendToBack'),
      t('appCtxLock'),
      '|',
      t('appCtxViewAltText'),
      expect.any(String),
      '|',
      t('ribbonNewComment'),
    ])
    for (const absent of ['appCtxSizePosition', 'appCtxHyperlink', 'appCtxGroup'] as const)
      expect(find(items, t(absent))).toBeUndefined()
    find(items, t('appCtxTranslate'))!.onClick!()
    expect(run).toHaveBeenLastCalledWith('translate')
    expect(find(items, t('appCtxBringToFront'))!.sub!.map((i) => i?.label)).toEqual([
      t('appCtxBringToFront'),
      t('appCtxBringForward'),
    ])
  })

  it('a chart and a table have no Hyperlink row; Insert > Link still links them', () => {
    for (const type of ['chart', 'table']) {
      const ctx = makeCtx({
        ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 'o1' },
        selectedIds: ['o1'],
        slide: { nodes: [{ type, sourceId: 'o1', cells: [], rows: [], cols: [] }] },
      })
      expect(find(buildCtxItems(ctx), t('appCtxHyperlink'))).toBeUndefined()
    }
  })

  it('Size and Position opens the format pane on its size tab', () => {
    const ctx = shapeCtx()
    const items = buildCtxItems(ctx)
    find(items, t('appCtxSizePosition'))?.onClick?.()
    expect(ctx.openFormat).toHaveBeenCalledWith('size')
    find(items, t('appCtxFormatTyped', { type: t('paneFormatShape') }))?.onClick?.()
    expect(ctx.openFormat).toHaveBeenLastCalledWith()
  })

  it('Set as Default Shape persists the fill and line new shapes start with', () => {
    expect(defaultShapeStyle()).toEqual({ fillColor: '#C43E1C' })
    find(buildCtxItems(shapeCtx()), t('appCtxSetDefaultShape'))?.onClick?.()
    expect(defaultShapeStyle()).toEqual({
      fillColor: '#112233',
      stroke: { color: '#445566', widthPt: 2 },
    })
  })

  it('connectors offer neither Edit Points nor Set as Default Shape Style', () => {
    const items = buildCtxItems(
      makeCtx({ ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 'c1' }, selectedIds: ['c1'] }),
    )
    expect(find(items, t('appCtxEditPoints'))).toBeUndefined()
    expect(find(items, t('appCtxSetDefaultShape'))).toBeUndefined()
  })
})

describe('picture context menu', () => {
  beforeEach(() => vi.clearAllMocks())

  it('has Change Picture in the edit group and Crop with the format rows', () => {
    const ctx = makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 'p1' },
      selectedIds: ['p1'],
    })
    const items = buildCtxItems(ctx)
    expect(labels(items)).toEqual([
      t('appCtxCut'),
      t('appCtxCopy'),
      t('appCtxPaste'),
      '|',
      t('ribbonReplacePicture'),
      '|',
      t('appCtxGroup'),
      t('appCtxBringToFront'),
      t('appCtxSendToBack'),
      t('appCtxLock'),
      '|',
      t('appCtxHyperlink'),
      '|',
      t('appCtxSaveAsPicture'),
      '|',
      t('redactMenuLabel'),
      t('appCtxCropPicture'),
      t('ribbonCropAuto'),
      t('appCtxViewAltText'),
      t('appCtxSizePosition'),
      t('appCtxFormatTyped', { type: t('paneFormatPicture') }),
      '|',
      t('ribbonNewComment'),
    ])
    expect(find(items, t('appCtxRemoveBackground'))).toBeUndefined()
    expect(find(items, t('appCtxEditText'))).toBeUndefined()
    expect(find(items, t('appCtxSetDefaultShape'))).toBeUndefined()
    // Change Picture is a submenu: a file, or the picture on the Clipboard
    const change = find(items, t('ribbonReplacePicture'))!
    expect(change.sub!.map((i) => i!.label)).toEqual([
      t('ribbonPicChangeFile'),
      t('ribbonPicChangeClipboard'),
    ])
    change.sub![0]!.onClick?.()
    expect(pictureEditActions.replacePicture).toHaveBeenCalledWith(ctx)
    change.sub![1]!.onClick?.()
    expect(pictureFormatActions.replacePictureFromClipboard).toHaveBeenCalledWith(ctx)
    find(items, t('ribbonCropAuto'))!.onClick?.()
    expect(pictureFormatActions.runCropCommand).toHaveBeenCalledWith(expect.any(Function), {
      kind: 'auto',
    })
  })

  it('has View Picture only for a picture with image data that is not a media poster frame', () => {
    expect(appEn.appCtxViewPicture).toBe('View Picture')
    const openPictureViewer = vi.fn()
    const menu = (node: Record<string, unknown>) => {
      const ctx = makeCtx({
        ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 'p1' },
        selectedIds: ['p1'],
        slide: { nodes: [{ ...node, type: 'picture', sourceId: 'p1' }] },
        openPictureViewer,
      })
      return buildCtxItems(ctx)
    }
    const dataUrl = 'data:image/png;base64,AAAA'
    // a plain picture: the row opens the viewer on the picture's own image
    const plain = menu({ dataUrl })
    const row = find(plain, t('appCtxViewPicture'))
    expect(row).toBeDefined()
    row!.onClick?.()
    expect(openPictureViewer).toHaveBeenCalledWith('p1', dataUrl)
    // it sits with Change Picture, ahead of the arrange rows
    expect(labels(plain).slice(4, 7)).toEqual([
      t('ribbonReplacePicture'),
      t('appCtxViewPicture'),
      '|',
    ])
    // a media poster frame plays instead
    expect(
      find(menu({ dataUrl, media: { kind: 'video' } }), t('appCtxViewPicture')),
    ).toBeUndefined()
    // a picture nothing has loaded image data for has nothing to show
    expect(find(menu({}), t('appCtxViewPicture'))).toBeUndefined()
  })

  it('has View Picture for a picture inside the entered group', () => {
    const openPictureViewer = vi.fn()
    const dataUrl = 'data:image/png;base64,AAAA'
    const member = { type: 'picture', sourceId: 'm1', dataUrl }
    const ctx = makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 'm1' },
      selectedIds: ['m1'],
      enteredGroupId: 'g1',
      slide: { nodes: [{ type: 'group', sourceId: 'g1', children: [member] }] },
      findNodeCtx: (id: string) => (id === 'm1' ? { node: member, groupId: 'g1' } : null),
      openPictureViewer,
    })
    find(buildCtxItems(ctx), t('appCtxViewPicture'))!.onClick?.()
    expect(openPictureViewer).toHaveBeenCalledWith('m1', dataUrl)
  })
})

describe('the Format row, named as PowerPoint names it', () => {
  const formatRow = (node: Record<string, unknown>) => {
    const ctx = makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 'n1' },
      selectedIds: ['n1'],
      selectedNode: node,
      slide: { nodes: [node] },
    })
    const rows = labels(buildCtxItems(ctx))
    return { ctx, rows }
  }
  const shape = t('appCtxFormatTyped', { type: t('paneFormatShape') })

  it('a shape, a text box, a group and a table are all Format Shape…', () => {
    for (const node of [
      { type: 'shape', sourceId: 'n1', fill: { kind: 'none' } },
      // a line or connector is a shape too
      { type: 'shape', sourceId: 'n1', line: { points: [] }, fill: { kind: 'none' } },
      { type: 'text', sourceId: 'n1', txBox: true, fill: { kind: 'none' }, text: { lines: [] } },
      { type: 'group', sourceId: 'n1', children: [] },
      { type: 'table', sourceId: 'n1', cells: [], rows: [], cols: [] },
    ]) {
      const { ctx, rows } = formatRow(node)
      expect(rows, node.type).toContain(shape)
      for (const old of ['paneFormatTextBox', 'paneFormatGroup', 'ribbonGroupTable'] as const)
        expect(rows, node.type).not.toContain(t('appCtxFormatTyped', { type: t(old) }))
      const items = buildCtxItems(ctx)
      items.find((i) => i?.label === shape)?.onClick?.()
      expect(ctx.openFormat, node.type).toHaveBeenCalledTimes(1)
    }
  })

  it('a picture is Format Picture…, a chart Format Chart Area…', () => {
    expect(formatRow({ type: 'picture', sourceId: 'n1' }).rows).toContain(
      t('appCtxFormatTyped', { type: t('paneFormatPicture') }),
    )
    const chart = formatRow({ type: 'chart', sourceId: 'n1', appCreated: true, styleInfo: {} })
    expect(chart.rows).toContain(t('appCtxFormatChartArea'))
    expect(chart.rows).not.toContain(t('appCtxFormatTyped', { type: t('ribbonChart') }))
    expect(appEn.appCtxFormatChartArea).toBe('Format Chart Area…')
    expect(appEn.appCtxFormatTyped.replace('{type}', panesEn.paneFormatShape)).toBe('Format Shape…')
    expect(appEn.appCtxFormatTyped.replace('{type}', panesEn.paneFormatPicture)).toBe(
      'Format Picture…',
    )
  })
})

describe('chart context menu (PowerPoint order)', () => {
  beforeEach(() => vi.clearAllMocks())

  const chartCtx = (kind: string, appCreated = true, presetKind = kind) => {
    const chart = { type: 'chart', sourceId: 'c1', appCreated, styleInfo: { kind, presetKind } }
    return makeCtx({
      ctxMenu: { kind: 'element', x: 0, y: 0, targetId: 'c1' },
      selectedIds: ['c1'],
      selectedNode: chart,
      slide: { nodes: [chart] },
    })
  }

  it('follows PowerPoint: clipboard, type and data, arrange, save, format, comment', () => {
    expect(labels(buildCtxItems(chartCtx('bar')))).toEqual([
      t('appCtxCut'),
      t('appCtxCopy'),
      t('appCtxPaste'),
      '|',
      t('ribbonChangeChartType'),
      t('ribbonEditData'),
      '|',
      t('ribbonReorderObjects'),
      t('ribbonReorderOverlapping'),
      '|',
      t('appCtxGroup'),
      t('appCtxBringToFront'),
      t('appCtxSendToBack'),
      t('appCtxLock'),
      '|',
      t('appCtxSaveAsPicture'),
      '|',
      t('appCtxViewAltText'),
      t('appCtxFormatChartArea'),
      '|',
      t('ribbonNewComment'),
    ])
  })

  // the flyout's rows, without the rules between PowerPoint's categories
  const typeRows = (ctx: ReturnType<typeof chartCtx>) =>
    find(buildCtxItems(ctx), t('ribbonChangeChartType'))!.sub!.filter(
      (i): i is CtxItem => i !== null,
    )
  const row = (rows: CtxItem[], label: string) => rows.find((i) => i.label === label)!

  it('Change Chart Type lists the kinds the chart can become, checks its own and applies a pick', () => {
    const rows = typeRows(chartCtx('waterfall'))
    const kinds = rows.map((i) => i.label)
    expect(kinds).toContain(t('ribbonChartKindFunnel'))
    expect(kinds).not.toContain(t('ribbonChartKindLineMarkers'))
    expect(rows.find((i) => i.checked)!.label).toBe(t('ribbonChartKindWaterfall'))
    row(rows, t('ribbonChartKindFunnel')).onClick!()
    expect(styleActions.onEditChart).toHaveBeenCalledWith(expect.anything(), { kind: 'funnel' })

    expect(typeRows(chartCtx('bar')).map((i) => i.label)).not.toContain(t('ribbonChartKindFunnel'))
  })

  it("the flyout is in PowerPoint's order under its names, a rule between its categories", () => {
    const sub = find(buildCtxItems(chartCtx('bar')), t('ribbonChangeChartType'))!.sub!
    expect(sub.map((i) => (i ? i.label : '|')).slice(0, 22)).toEqual([
      t('ribbonChartGalleryBar'),
      t('ribbonChartGalleryBarStacked'),
      t('ribbonChartKindBarPercentStacked'),
      t('ribbonChartKindBar3D'),
      t('ribbonChartKindBar3DStacked'),
      t('ribbonChartKindBar3DPercentStacked'),
      t('ribbonChartSub3DColumn'),
      t('ribbonChartKindBarHClustered'),
      t('ribbonChartKindBarHStacked'),
      t('ribbonChartKindBarHPercentStacked'),
      t('ribbonChartKindBarH3D'),
      t('ribbonChartKindBarH3DStacked'),
      t('ribbonChartKindBarH3DPercentStacked'),
      '|',
      t('ribbonChartKindLine'),
      t('ribbonChartKindLineStacked'),
      t('ribbonChartKindLinePercentStacked'),
      t('ribbonChartKindLineMarkers'),
      t('ribbonChartKindLineStackedMarkers'),
      t('ribbonChartKindLinePercentStackedMarkers'),
      t('ribbonChartKindLine3D'),
      t('ribbonChartKindArea'),
    ])
  })

  it('a horizontal bar chart checks Clustered Bar, and picking the row it is already on changes nothing', () => {
    const rows = typeRows(chartCtx('bar', true, 'barH'))
    expect(rows.filter((i) => i.checked).map((i) => i.label)).toEqual([
      t('ribbonChartKindBarHClustered'),
    ])
    row(rows, t('ribbonChartKindBarHClustered')).onClick!()
    expect(styleActions.onEditChart).not.toHaveBeenCalled()
    row(rows, t('ribbonChartGalleryBar')).onClick!()
    expect(styleActions.onEditChart).toHaveBeenCalledWith(expect.anything(), { kind: 'bar' })
  })

  it('a 100% stacked column checks its own row, not Stacked Column', () => {
    const rows = typeRows(chartCtx('barStacked', true, 'barPercentStacked'))
    expect(rows.filter((i) => i.checked).map((i) => i.label)).toEqual([
      t('ribbonChartKindBarPercentStacked'),
    ])
    row(rows, t('ribbonChartKindBarPercentStacked')).onClick!()
    expect(styleActions.onEditChart).not.toHaveBeenCalled()
  })

  it('a bubble and a stock chart are offered and marked as themselves, and can still become plain kinds', () => {
    const bubble = typeRows(chartCtx('scatter', true, 'bubble'))
    expect(bubble.filter((i) => i.checked).map((i) => i.label)).toEqual([
      t('ribbonChartKindBubble'),
    ])
    row(bubble, t('ribbonChartKindBubble')).onClick!()
    expect(styleActions.onEditChart).not.toHaveBeenCalled()
    expect(bubble.map((i) => i.label)).toContain(t('ribbonChartKindScatterLinesMarkers'))

    const stock = typeRows(chartCtx('line', true, 'stockOHLC'))
    expect(stock.filter((i) => i.checked).map((i) => i.label)).toEqual([
      t('ribbonChartKindStockOHLC'),
    ])
    expect(stock.map((i) => i.label)).not.toContain(t('ribbonChartKindStockHLC'))
    row(stock, t('ribbonChartKindStockOHLC')).onClick!()
    expect(styleActions.onEditChart).not.toHaveBeenCalled()
  })

  it('Edit Data opens the data dialog; a chart this app cannot rebuild has both rows disabled', () => {
    const ctx = chartCtx('bar')
    find(buildCtxItems(ctx), t('ribbonEditData'))!.onClick!()
    expect(styleActions.openChartDataDialog).toHaveBeenCalledWith(ctx)
    const foreign = buildCtxItems(chartCtx('bar', false))
    expect(find(foreign, t('ribbonChangeChartType'))!.disabled).toBe(true)
    expect(find(foreign, t('ribbonEditData'))!.disabled).toBe(true)
  })
})
