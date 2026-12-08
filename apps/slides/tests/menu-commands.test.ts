import { beforeEach, describe, expect, it, vi } from 'vitest'
import { COMMANDS, type CommandId } from '../src/shared/commands'
import { MENU_LAYOUT, type MenuNode } from '../src/shared/menu-layout'
import { applyMenuEnabled, menuItemId } from '../src/main/menu-checks'

type MenuPick = { cmd: CommandId; payload?: string }
import {
  MENU_HANDLERS,
  checkedMenuCommands,
  disabledMenuCommands,
  runMenuCommand,
  runRibbonCommand,
  type CommandHost,
} from '../src/renderer/commands/menu-commands'
import * as arrangeActions from '../src/renderer/arrange-actions'
import * as clipboardActions from '../src/renderer/clipboard-actions'
import * as fileActions from '../src/renderer/file-actions'
import * as insertActions from '../src/renderer/insert-actions'
import * as showActions from '../src/renderer/show-actions'
import * as slideActions from '../src/renderer/slide-actions'
import * as tableActions from '../src/renderer/table-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import { beginReuse, endReuse, pickReuseSource } from '../src/renderer/reuse-slides'

vi.mock('@genoffice/ui', () => ({ WORDART_PRESETS: [{ id: 'blue' }] }))
vi.mock('../src/renderer/insert-presets', () => ({
  CHART_GALLERY: [{ kind: 'bar' }, { kind: 'pie' }],
  SMARTART_GALLERY: [{ layout: 'list' }],
  CONVERT_SMARTART: [{ layout: 'list', key: 'ribbonSmartArtVerticalBulletList' }],
}))
vi.mock('../src/renderer/arrange-actions', () => ({
  lockTargets: vi.fn(() => []),
  toggleLock: vi.fn(),
  canReorderObjects: vi.fn(() => false),
  canReorderOverlapping: vi.fn(() => false),
  alignSelected: vi.fn(),
  reorderSelected: vi.fn(),
  groupSelected: vi.fn(),
  ungroupSelected: vi.fn(),
  regroupSelected: vi.fn(),
  regroupCandidates: vi.fn(() => null),
  rotateSelected: vi.fn(),
  flipSelected: vi.fn(),
}))
vi.mock('../src/renderer/clipboard-actions', () => ({
  deleteSelected: vi.fn(),
  duplicateSelected: vi.fn(),
  copyFormat: vi.fn(),
  pasteFormat: vi.fn(),
}))
vi.mock('../src/renderer/insert-actions', () => ({
  insertChart: vi.fn(),
  insertSmartArt: vi.fn(),
  insertWordArt: vi.fn(),
  insertField: vi.fn(),
  insertImage: vi.fn(),
  insertMediaFile: vi.fn(),
  openHeaderFooter: vi.fn(),
  openLinkDialog: vi.fn(),
}))
vi.mock('../src/renderer/file-actions', () => ({ flushActiveEdit: vi.fn(async () => {}) }))
vi.mock('../src/renderer/model3d/actions', () => ({ insertModel3dFile: vi.fn() }))
vi.mock('../src/renderer/picture-edit-actions', () => ({ startCrop: vi.fn() }))
vi.mock('../src/renderer/show-actions', () => ({
  startSlideShow: vi.fn(),
  startPresenterView: vi.fn(),
  startRehearseShow: vi.fn(),
  startRecordShow: vi.fn(),
  setSlidesHidden: vi.fn(),
}))
vi.mock('../src/renderer/slide-actions', () => ({
  addSlide: vi.fn(),
  addSectionAt: vi.fn(),
  deleteSlides: vi.fn(),
  duplicateSlides: vi.fn(),
  removeSectionAt: vi.fn(),
  removeAllSections: vi.fn(),
  setSlideLayoutAt: vi.fn(),
}))
vi.mock('../src/renderer/style-actions', () => ({}))
vi.mock('../src/renderer/table-actions', () => ({
  tableTarget: vi.fn((ctx: { editingCell?: unknown; tableRange?: unknown }) =>
    ctx.editingCell ? { sourceId: 'tbl' } : (ctx.tableRange ?? null),
  ),
  tableTargetOrAll: vi.fn(
    (ctx: { tableRange?: unknown; selectedNode?: { type: string } }) =>
      ctx.tableRange ?? (ctx.selectedNode?.type === 'table' ? { sourceId: 'tbl' } : null),
  ),
  insertAtTarget: vi.fn(),
  deleteAtTarget: vi.fn(),
  mergeTarget: vi.fn(),
  splitTarget: vi.fn(),
  anchorTarget: vi.fn(),
  distributeTarget: vi.fn(),
  marginsTarget: vi.fn(),
  CELL_MARGIN_PRESETS: [
    { key: 'normal', margins: null },
    { key: 'wide', margins: { l: 1, r: 1, t: 1, b: 1 } },
  ],
}))

function makeCtx(over: Record<string, unknown> = {}): ActionCtx {
  return {
    slide: { nodes: [], hidden: false },
    slides: [{}, {}, {}],
    current: 1,
    selectedSlides: [1],
    selectedIds: [],
    findNodeCtx: () => null,
    sections: [],
    editing: null,
    editingCell: null,
    tableRange: null,
    setTableRange: vi.fn(),
    setEditingCell: vi.fn(),
    slideShow: null,
    presenter: null,
    masterItems: null,
    cropTarget: null,
    viewMode: 'normal',
    showRuler: false,
    showGuides: false,
    showGrid: false,
    animations: [],
    animPainter: null,
    setAnimPainter: vi.fn(),
    setStatus: vi.fn(),
    hasClipboard: false,
    setRenamingSec: vi.fn(),
    setCollapsedSecs: vi.fn(),
    setFindOpen: vi.fn(),
    undo: vi.fn(),
    ...over,
  } as unknown as ActionCtx
}

function makeHost(): CommandHost {
  return new Proxy({} as Record<string, ReturnType<typeof vi.fn>>, {
    get: (target, name: string) => (target[name] ??= vi.fn()),
  }) as unknown as CommandHost
}

describe('slides menu commands', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
    endReuse()
  })

  it('Reuse Slides runs one at a time: a second command before the first has ended does nothing', async () => {
    const host = makeHost()
    runMenuCommand('reuse-slides', makeCtx(), host)
    runMenuCommand('reuse-slides', makeCtx(), host)
    await Promise.resolve()
    await Promise.resolve()
    expect(host.openReuseSlides).toHaveBeenCalledTimes(1)
    // still held while the picker and the load are up
    runMenuCommand('reuse-slides', makeCtx(), host)
    await Promise.resolve()
    expect(host.openReuseSlides).toHaveBeenCalledTimes(1)

    endReuse()
    runMenuCommand('reuse-slides', makeCtx(), host)
    await Promise.resolve()
    await Promise.resolve()
    expect(host.openReuseSlides).toHaveBeenCalledTimes(2)
    expect(disabledMenuCommands(makeCtx({ overlayOpen: true }))).toContain('reuse-slides')
  })

  it('a pick ends the Reuse Slides flow whatever it gives: with the pane open the command asks again', async () => {
    const api = { reusePick: vi.fn(), reuseClose: vi.fn(async () => {}) }
    vi.stubGlobal('slidesApi', api)
    Object.assign(window, { slidesApi: api })
    const ctx = makeCtx()
    for (const answer of [null, { path: '/x.pptx', slides: [] }]) {
      expect(beginReuse()).toBe(true)
      api.reusePick.mockResolvedValueOnce(answer)
      expect(await pickReuseSource(ctx)).toBeNull()
      expect(beginReuse()).toBe(true)
      endReuse()
    }
    expect(api.reuseClose).toHaveBeenCalledTimes(1)
    expect(beginReuse()).toBe(true)
    api.reusePick.mockResolvedValueOnce({ path: '/x.pptx', slides: [{}] })
    expect(await pickReuseSource(ctx)).not.toBeNull()
    expect(beginReuse()).toBe(true)

    // an unreadable second file leaves the file the pane shows loaded
    api.reusePick.mockResolvedValueOnce({ path: '/y.pptx', slides: [] })
    expect(await pickReuseSource(ctx, true)).toBeNull()
    expect(api.reuseClose).toHaveBeenCalledTimes(1)
    expect(beginReuse()).toBe(true)
    endReuse()
    vi.unstubAllGlobals()
  })

  it('has a handler for every command', () => {
    expect(Object.keys(MENU_HANDLERS).sort()).toEqual(Object.keys(COMMANDS).sort())
  })

  it('lets only Save through while the master view is open', () => {
    const host = makeHost()
    const ctx = makeCtx({ masterItems: [{}] })
    runMenuCommand('undo', ctx, host)
    runMenuCommand('delete-slide', ctx, host)
    runMenuCommand('save', ctx, host)
    expect(ctx.undo).not.toHaveBeenCalled()
    expect(slideActions.deleteSlides).not.toHaveBeenCalled()
    expect(host.save).toHaveBeenCalledTimes(1)
  })

  it('opens another master from the open one, and leaves the open one alone', () => {
    const host = makeHost()
    const ctx = makeCtx({ masterItems: [{}], masterView: 'notes' })
    runMenuCommand('notes-master', ctx, host)
    expect(host.enterMasterView).not.toHaveBeenCalled()
    runMenuCommand('handout-master', ctx, host)
    runMenuCommand('slide-master', ctx, host)
    expect(vi.mocked(host.enterMasterView).mock.calls).toEqual([['handout'], ['slide']])
    expect(checkedMenuCommands(ctx)).toContain('notes-master')
    expect(checkedMenuCommands(ctx)).not.toContain('slide-master')
    expect(checkedMenuCommands(makeCtx({}))).not.toContain('notes-master')
  })

  it('opens Paste Special and previews the transition through the host', () => {
    const host = makeHost()
    runMenuCommand('paste-special', makeCtx(), host)
    runMenuCommand('paste-match-formatting', makeCtx(), host)
    runMenuCommand('preview-transition', makeCtx(), host)
    expect(host.openPasteSpecial).toHaveBeenCalledTimes(1)
    expect(host.pasteMatchFormatting).toHaveBeenCalledTimes(1)
    expect(host.previewTransition).toHaveBeenCalledTimes(1)
    runMenuCommand('paste-special', makeCtx({ viewMode: 'reading' }), host)
    expect(host.openPasteSpecial).toHaveBeenCalledTimes(1)
  })

  it("Animation Painter picks up the selected object's animations and shows as checked", () => {
    const animations = [
      { sourceId: 'a', effect: 'fade' },
      { sourceId: 'b', effect: 'wipe' },
    ]
    const ctx = makeCtx({ animations, selectedIds: ['a'] })
    runMenuCommand('animation-painter', ctx, makeHost())
    expect(ctx.setAnimPainter).toHaveBeenCalledWith([animations[0]])
    expect(checkedMenuCommands(makeCtx({ animPainter: animations }))).toContain('animation-painter')
  })

  it('inserts the chart kind the menu item stands for, and nothing for an unknown one', () => {
    const ctx = makeCtx()
    runMenuCommand('insert-chart', ctx, makeHost(), 'pie')
    expect(insertActions.insertChart).toHaveBeenCalledWith(ctx, 'pie')
    runMenuCommand('insert-chart', ctx, makeHost(), 'treemap')
    expect(insertActions.insertChart).toHaveBeenCalledTimes(1)
  })

  it('reorders the selected shape, not text being edited or typed into a field', () => {
    const selected = makeCtx({ selectedIds: ['a'] })
    runMenuCommand('bring-to-front', selected, makeHost())
    expect(arrangeActions.reorderSelected).toHaveBeenCalledWith(selected, 'a', 'front')

    runMenuCommand('bring-to-front', makeCtx({ selectedIds: ['a'], editing: {} }), makeHost())
    const input = document.createElement('input')
    document.body.append(input)
    input.focus()
    runMenuCommand('bring-to-front', selected, makeHost())
    runMenuCommand('duplicate', selected, makeHost())
    expect(arrangeActions.reorderSelected).toHaveBeenCalledTimes(1)
    expect(clipboardActions.duplicateSelected).not.toHaveBeenCalled()
  })

  it('leaves the deck alone in reading view and while a show runs', () => {
    runMenuCommand('duplicate-slide', makeCtx({ viewMode: 'reading' }), makeHost())
    runMenuCommand('duplicate-slide', makeCtx({ slideShow: {} }), makeHost())
    expect(slideActions.duplicateSlides).not.toHaveBeenCalled()
    const ctx = makeCtx()
    runMenuCommand('duplicate-slide', ctx, makeHost())
    expect(slideActions.duplicateSlides).toHaveBeenCalledWith(ctx, [1])
  })

  it('switches the view after an open text edit is committed', async () => {
    const host = makeHost()
    runMenuCommand('view-sorter', makeCtx({ editing: {} }), host)
    expect(host.setViewMode).not.toHaveBeenCalled()
    await Promise.resolve()
    expect(host.setViewMode).toHaveBeenCalledWith('sorter')
  })

  it('renames and removes the section the current slide is in', () => {
    const sections = [
      { id: 's1', name: 'Intro', slideIndices: [0] },
      { id: 's2', name: 'Body', slideIndices: [1, 2] },
    ]
    const ctx = makeCtx({ sections })
    runMenuCommand('rename-section', ctx, makeHost())
    expect(ctx.setRenamingSec).toHaveBeenCalledWith({ id: 's2', value: 'Body' })
    runMenuCommand('remove-section', ctx, makeHost())
    expect(slideActions.removeSectionAt).toHaveBeenCalledWith(ctx, 's2')

    const bare = makeCtx()
    runMenuCommand('rename-section', bare, makeHost())
    expect(bare.setRenamingSec).not.toHaveBeenCalled()
  })

  it.each([
    ['play-from-start', true],
    ['play-from-current', false],
  ] as const)('%s keeps its chord with a field, the text editor and a crop', (id, fromStart) => {
    const ctx = makeCtx()
    runMenuCommand(id, ctx, makeHost(), undefined, true)
    expect(showActions.startSlideShow).toHaveBeenCalledWith(ctx, fromStart)

    runMenuCommand(id, makeCtx({ editing: {} }), makeHost(), undefined, true)
    runMenuCommand(id, makeCtx({ cropTarget: {} }), makeHost(), undefined, true)
    const area = document.createElement('textarea')
    document.body.append(area)
    area.focus()
    runMenuCommand(id, ctx, makeHost(), undefined, true)
    // a command whose source is not known is held back like the chord
    runMenuCommand(id, ctx, makeHost())
    expect(showActions.startSlideShow).toHaveBeenCalledTimes(1)
  })

  it.each([
    ['play-from-start', true],
    ['play-from-current', false],
  ] as const)('%s typed into the text of a slide starts the show', (id, fromStart) => {
    const editor = document.createElement('div')
    editor.className = 'slide-text-editor'
    editor.tabIndex = 0
    document.body.append(editor)
    editor.focus()
    const ctx = makeCtx({ editing: {} })
    runMenuCommand(id, ctx, makeHost(), undefined, true)
    expect(showActions.startSlideShow).toHaveBeenCalledWith(ctx, fromStart)
    editor.remove()
  })

  it.each([
    ['play-from-start', true],
    ['play-from-current', false],
  ] as const)('%s typed into a SmartArt item edited in place starts the show', (id, fromStart) => {
    const item = document.createElement('textarea')
    item.className = 'smartart-inline-edit'
    document.body.append(item)
    item.focus()
    const ctx = makeCtx()
    runMenuCommand(id, ctx, makeHost(), undefined, true)
    expect(showActions.startSlideShow).toHaveBeenCalledWith(ctx, fromStart)
    item.remove()
  })

  it.each([
    ['play-from-start', true],
    ['play-from-current', false],
  ] as const)('%s clicked in the menu starts the show wherever focus is', (id, fromStart) => {
    const area = document.createElement('textarea')
    document.body.append(area)
    area.focus()
    const ctx = makeCtx({ editing: {} })
    runMenuCommand(id, ctx, makeHost(), undefined, false)
    expect(showActions.startSlideShow).toHaveBeenCalledWith(ctx, fromStart)
  })

  it('runs an arrange command from the ribbon while a field has focus, never from a chord', () => {
    const input = document.createElement('input')
    document.body.append(input)
    input.focus()
    const ctx = makeCtx({ selectedIds: ['a', 'b'] })
    runMenuCommand('group', ctx, makeHost())
    expect(arrangeActions.groupSelected).not.toHaveBeenCalled()
    runRibbonCommand('group', ctx, makeHost())
    expect(arrangeActions.groupSelected).toHaveBeenCalledWith(ctx)

    // the ribbon's leniency ends with the click it served
    vi.clearAllMocks()
    runMenuCommand('group', ctx, makeHost())
    expect(arrangeActions.groupSelected).not.toHaveBeenCalled()
  })

  it('still needs a selection and an editable deck from the ribbon', () => {
    runRibbonCommand('bring-to-front', makeCtx(), makeHost())
    runRibbonCommand('bring-to-front', makeCtx({ selectedIds: ['a'], slideShow: {} }), makeHost())
    expect(arrangeActions.reorderSelected).not.toHaveBeenCalled()
  })

  it('opens Find while text is being edited, once the edit is committed', async () => {
    let committed = false
    vi.mocked(fileActions.flushActiveEdit).mockImplementationOnce(async () => {
      committed = true
    })
    const ctx = makeCtx({ editing: { sourceId: 'a' } })
    vi.mocked(ctx.setFindOpen).mockImplementation(() => expect(committed).toBe(true))
    for (const id of ['find', 'replace'] as const) {
      runMenuCommand(id, ctx, makeHost())
      await Promise.resolve()
    }
    expect(ctx.setFindOpen).toHaveBeenCalledTimes(2)
    expect(ctx.setFindOpen).toHaveBeenCalledWith(true)

    const showing = makeCtx({ slideShow: {} })
    runMenuCommand('find', showing, makeHost())
    await Promise.resolve()
    expect(showing.setFindOpen).not.toHaveBeenCalled()
  })

  it('opens Symbol only while text is being edited, and greys it out otherwise', () => {
    const idleHost = makeHost()
    runMenuCommand('insert-symbol', makeCtx(), idleHost)
    expect(idleHost.openSymbol).not.toHaveBeenCalled()
    expect(disabledMenuCommands(makeCtx())).toContain('insert-symbol')

    for (const over of [{ editing: { sourceId: 'a' } }, { editingCell: { sourceId: 't' } }]) {
      const host = makeHost()
      runMenuCommand('insert-symbol', makeCtx(over), host)
      expect(host.openSymbol).toHaveBeenCalledTimes(1)
      expect(disabledMenuCommands(makeCtx(over))).not.toContain('insert-symbol')
    }
  })

  it('a diagram this app cannot lay out greys Change Layout, Change Colors, SmartArt Styles and Reset Graphic', () => {
    const diagram = (smartArt: object) => ({ type: 'group', sourceId: 'g', smartArt })
    const said = { items: [], nodes: [], ids: [] }
    const laid = ['smartart-layout', 'smartart-colors', 'smartart-style', 'smartart-reset']
    const textOnly = disabledMenuCommands(
      makeCtx({
        selectedIds: ['g'],
        selectedNode: diagram({ ...said, layout: '', textOnly: true }),
      }),
    )
    expect(textOnly).toEqual(expect.arrayContaining(laid))
    expect(textOnly).not.toContain('smartart-convert')
    const own = disabledMenuCommands(
      makeCtx({ selectedIds: ['g'], selectedNode: diagram({ ...said, layout: 'basicProcess' }) }),
    )
    for (const id of laid) expect(own, id).not.toContain(id)
  })

  it('Right to Left is for every diagram, and Layout for a box picked in an Organization Chart', () => {
    const smartArtEdit = vi.fn(async () => null)
    Object.assign(window, { slidesApi: { smartArtEdit } })
    const said = { items: [{ text: 'Lead', children: [{ text: 'A' }] }], nodes: [], ids: [] }
    const on = (layout: string, pick: number[] | null, more: object = {}) =>
      makeCtx({
        selectedIds: ['g'],
        selectedNode: { type: 'group', sourceId: 'g', smartArt: { ...said, layout, ...more } },
        smartArtPick: pick && { sourceId: 'g', path: pick },
        editingActiveRef: { current: false },
      })
    const rtl = 'smartart-right-to-left'
    for (const layout of ['basicProcess', 'basicPyramid', 'verticalBulletList'])
      expect(disabledMenuCommands(on(layout, null)), layout).not.toContain(rtl)
    expect(disabledMenuCommands(on('', null, { textOnly: true }))).not.toContain(rtl)
    expect(disabledMenuCommands(makeCtx())).toEqual(
      expect.arrayContaining([rtl, 'smartart-branch']),
    )
    expect(disabledMenuCommands(on('organizationChart', null))).toContain('smartart-branch')
    expect(disabledMenuCommands(on('basicProcess', [0]))).toContain('smartart-branch')
    expect(disabledMenuCommands(on('organizationChart', [0, 0]))).not.toContain('smartart-branch')

    runRibbonCommand('smartart-branch', on('organizationChart', null), makeHost(), 'both')
    runRibbonCommand('smartart-branch', on('basicProcess', [0]), makeHost(), 'both')
    runRibbonCommand('smartart-branch', on('organizationChart', [0]), makeHost(), 'sideways')
    expect(smartArtEdit).not.toHaveBeenCalled()
  })

  it('the colours or the style a diagram already has, picked again, sends nothing', () => {
    const smartArtEdit = vi.fn(async () => null)
    Object.assign(window, { slidesApi: { smartArtEdit } })
    const smartArt = {
      items: [],
      nodes: [],
      ids: [],
      layout: 'basicProcess',
      colors: 'colorful',
      style: 'intense',
    }
    const ctx = makeCtx({
      selectedIds: ['g'],
      selectedNode: { type: 'group', sourceId: 'g', smartArt },
    })
    runRibbonCommand('smartart-colors', ctx, makeHost(), 'colorful')
    runRibbonCommand('smartart-style', ctx, makeHost(), 'intense')
    expect(smartArtEdit).not.toHaveBeenCalled()
  })

  it('Recolor Pictures in SmartArt Graphic needs a picture in the diagram, and turns the option over', async () => {
    const smartArtEdit = vi.fn(async () => null)
    Object.assign(window, { slidesApi: { smartArtEdit } })
    const said = { items: [], nodes: [], ids: [], layout: 'verticalPictureAccentList' }
    const slot = (filled: boolean) => ({ path: [0], x: 0, y: 0, w: 9, h: 9, filled })
    const on = (smartArt: object) =>
      makeCtx({
        selectedIds: ['g'],
        selectedNode: { type: 'group', sourceId: 'g', smartArt },
        editingActiveRef: { current: false },
      })
    const id = 'smartart-recolor-pictures'
    expect(disabledMenuCommands(makeCtx())).toContain(id)
    expect(disabledMenuCommands(on({ ...said, slots: [slot(false)] }))).toContain(id)
    expect(disabledMenuCommands(on({ ...said, layout: '', textOnly: true }))).toContain(id)
    runRibbonCommand(id, on({ ...said, slots: [slot(false)] }), makeHost())
    await Promise.resolve()
    expect(smartArtEdit).not.toHaveBeenCalled()

    const filled = on({ ...said, slots: [slot(false), slot(true)] })
    expect(disabledMenuCommands(filled)).not.toContain(id)
    runRibbonCommand(id, filled, makeHost())
    await vi.waitFor(() => expect(smartArtEdit).toHaveBeenCalledTimes(1))
    expect(smartArtEdit).toHaveBeenLastCalledWith(
      expect.objectContaining({ sourceId: 'g', edit: { kind: 'recolorPictures', on: true } }),
    )
    // a file that has it on can turn it off, whatever places this app knows of
    const already = on({ ...said, recolor: true })
    expect(disabledMenuCommands(already)).not.toContain(id)
    runRibbonCommand(id, already, makeHost())
    await vi.waitFor(() => expect(smartArtEdit).toHaveBeenCalledTimes(2))
    expect(smartArtEdit).toHaveBeenLastCalledWith(
      expect.objectContaining({ edit: { kind: 'recolorPictures', on: false } }),
    )
  })

  it('Convert to SmartArt needs one text shape, and converts it to the picked layout', async () => {
    expect(disabledMenuCommands(makeCtx())).toContain('convert-to-smartart')
    const node = { type: 'text', sourceId: 'a', text: { lines: [{ runs: [{ text: 'One' }] }] } }
    const ctx = makeCtx({
      selectedIds: ['a'],
      findNodeCtx: () => ({ node }),
      editingActiveRef: { current: false },
      setEditing: vi.fn(),
      applySlide: vi.fn(),
      setSelectedIds: vi.fn(),
    })
    expect(disabledMenuCommands(ctx)).not.toContain('convert-to-smartart')
    const convertToSmartArt = vi.fn(async () => ({ slide: {}, sourceId: 'g' }))
    Object.assign(window, { slidesApi: { convertToSmartArt } })
    const host = { ...makeHost(), actionCtx: () => ctx }
    runMenuCommand('convert-to-smartart', ctx, host, 'spiral')
    runMenuCommand('convert-to-smartart', ctx, host, 'list')
    await vi.waitFor(() => expect(ctx.setSelectedIds).toHaveBeenCalledWith(['g']))
    expect(convertToSmartArt.mock.calls).toEqual([
      [{ slideIndex: 1, sourceId: 'a', layout: 'list' }],
    ])
    expect(ctx.applySlide).toHaveBeenCalledWith(1, {})
  })

  it('opens Replace Fonts once an open text edit is committed, and the view Zoom dialog', async () => {
    let committed = false
    vi.mocked(fileActions.flushActiveEdit).mockImplementationOnce(async () => {
      committed = true
    })
    const host = makeHost()
    vi.mocked(host.openReplaceFonts).mockImplementation(() => expect(committed).toBe(true))
    runMenuCommand('replace-fonts', makeCtx({ editing: { sourceId: 'a' } }), host)
    await Promise.resolve()
    expect(host.openReplaceFonts).toHaveBeenCalledTimes(1)

    runMenuCommand('zoom-dialog', makeCtx(), host)
    expect(host.openViewZoom).toHaveBeenCalledTimes(1)

    const reading = makeHost()
    runMenuCommand('replace-fonts', makeCtx({ viewMode: 'reading' }), reading)
    await Promise.resolve()
    expect(reading.openReplaceFonts).not.toHaveBeenCalled()
  })

  it('commits the open text edit before the slide is reset to its layout', async () => {
    const order: string[] = []
    vi.mocked(fileActions.flushActiveEdit).mockImplementationOnce(async () => {
      order.push('flush')
    })
    vi.mocked(slideActions.setSlideLayoutAt).mockImplementationOnce(async () => {
      order.push('reset')
    })
    runRibbonCommand('reset-slide', makeCtx({ editing: { sourceId: 'a' } }), makeHost())
    expect(order).toEqual(['flush'])
    await Promise.resolve()
    await Promise.resolve()
    expect(order).toEqual(['flush', 'reset'])
  })

  it('resets the current slide to its layout and clears or folds the sections', async () => {
    const sections = [
      { id: 's1', name: 'Intro', slideIndices: [0] },
      { id: 's2', name: 'Body', slideIndices: [1, 2] },
    ]
    const ctx = makeCtx({ sections })
    runRibbonCommand('reset-slide', ctx, makeHost())
    await Promise.resolve()
    expect(slideActions.setSlideLayoutAt).toHaveBeenCalledWith(ctx, 1)
    runRibbonCommand('remove-all-sections', ctx, makeHost())
    expect(slideActions.removeAllSections).toHaveBeenCalledWith(ctx)
    runRibbonCommand('collapse-sections', ctx, makeHost())
    expect(ctx.setCollapsedSecs).toHaveBeenLastCalledWith(new Set(['s1', 's2']))
    runRibbonCommand('expand-sections', ctx, makeHost())
    expect(ctx.setCollapsedSecs).toHaveBeenLastCalledWith(new Set())
  })

  it('runs a table command on the cell being edited, once its text is committed', async () => {
    const ctx = makeCtx({ editingCell: { sourceId: 'tbl', row: 2, col: 1 } })
    runRibbonCommand('table-insert-row-above', ctx, makeHost())
    expect(fileActions.flushActiveEdit).toHaveBeenCalledWith(ctx)
    expect(tableActions.insertAtTarget).not.toHaveBeenCalled()
    await Promise.resolve()
    expect(tableActions.insertAtTarget).toHaveBeenCalledWith(ctx, 'above')
    runRibbonCommand('table-delete-col', ctx, makeHost())
    runRibbonCommand('table-merge-cells', ctx, makeHost())
    await Promise.resolve()
    expect(tableActions.deleteAtTarget).toHaveBeenLastCalledWith(ctx, 'col')
    expect(tableActions.mergeTarget).toHaveBeenCalledWith(ctx)
  })

  it('runs a table command on the picked cells with no cell open', async () => {
    const ref = { row: 0, col: 0 }
    const ctx = makeCtx({ tableRange: { sourceId: 'tbl', anchor: ref, focus: { row: 1, col: 1 } } })
    runRibbonCommand('table-merge-cells', ctx, makeHost())
    runRibbonCommand('table-insert-col-right', ctx, makeHost())
    await Promise.resolve()
    expect(tableActions.mergeTarget).toHaveBeenCalledWith(ctx)
    expect(tableActions.insertAtTarget).toHaveBeenCalledWith(ctx, 'right')
  })

  it('Cell Margins sets a preset or opens Custom Margins, and does neither with no table', async () => {
    const host = makeHost()
    runRibbonCommand('table-cell-margins', makeCtx(), host, 'wide')
    runRibbonCommand('table-cell-margins', makeCtx(), host, 'custom')
    await Promise.resolve()
    expect(tableActions.marginsTarget).not.toHaveBeenCalled()
    expect(host.openCellMarginsDialog).not.toHaveBeenCalled()

    const ctx = makeCtx({ selectedNode: { type: 'table', sourceId: 'tbl', cells: [] } })
    runRibbonCommand('table-cell-margins', ctx, host, 'wide')
    runRibbonCommand('table-cell-margins', ctx, host, 'normal')
    runRibbonCommand('table-cell-margins', ctx, host, 'custom')
    runRibbonCommand('table-cell-margins', ctx, host, 'nope')
    await Promise.resolve()
    await Promise.resolve()
    expect(vi.mocked(tableActions.marginsTarget).mock.calls.map((c) => c[1])).toEqual([
      { l: 1, r: 1, t: 1, b: 1 },
      null,
    ])
    expect(host.openCellMarginsDialog).toHaveBeenCalledTimes(1)
  })

  it('aligns and distributes over the whole table when only the table is selected', async () => {
    const ctx = makeCtx({ selectedNode: { type: 'table', sourceId: 'tbl', cells: [] } })
    runRibbonCommand('table-cell-middle', ctx, makeHost())
    runRibbonCommand('table-distribute-cols', ctx, makeHost())
    runRibbonCommand('table-insert-row-below', ctx, makeHost())
    await Promise.resolve()
    expect(tableActions.anchorTarget).toHaveBeenCalledWith(ctx, 'middle')
    expect(tableActions.distributeTarget).toHaveBeenCalledWith(ctx, 'cols')
    expect(tableActions.insertAtTarget).not.toHaveBeenCalled()
  })

  it('Select picks the whole table, or the rows and columns the pick crosses', async () => {
    const cells = [0, 1, 2].flatMap((row) => [0, 1, 2].map((col) => ({ row, col })))
    const ref = { row: 1, col: 2 }
    const ctx = makeCtx({
      selectedNode: { type: 'table', sourceId: 'tbl', cells },
      tableRange: { sourceId: 'tbl', anchor: ref, focus: ref },
    })
    runRibbonCommand('table-select', ctx, makeHost(), 'rows')
    await Promise.resolve()
    expect(ctx.setTableRange).toHaveBeenLastCalledWith({
      sourceId: 'tbl',
      anchor: { row: 1, col: 0 },
      focus: { row: 1, col: 2 },
    })
    runRibbonCommand('table-select', ctx, makeHost(), 'table')
    await Promise.resolve()
    expect(ctx.setTableRange).toHaveBeenLastCalledWith({
      sourceId: 'tbl',
      anchor: { row: 0, col: 0 },
      focus: { row: 2, col: 2 },
    })
  })

  it('deletes the selected table, and only a table', async () => {
    runRibbonCommand('table-delete', makeCtx({ selectedNode: { type: 'shape' } }), makeHost())
    await Promise.resolve()
    expect(clipboardActions.deleteSelected).not.toHaveBeenCalled()
    const ctx = makeCtx({ selectedNode: { type: 'table' }, selectedIds: ['tbl'] })
    runRibbonCommand('table-delete', ctx, makeHost())
    await Promise.resolve()
    expect(clipboardActions.deleteSelected).toHaveBeenCalledWith(ctx)
  })

  it('leaves the table alone when no cell is being edited or picked', async () => {
    runRibbonCommand('table-insert-col-right', makeCtx(), makeHost())
    const host = makeHost()
    runRibbonCommand('table-split-cell', makeCtx(), host)
    await Promise.resolve()
    expect(tableActions.insertAtTarget).not.toHaveBeenCalled()
    expect(host.openSplitCells).not.toHaveBeenCalled()
  })

  it('Split Cells asks for the counts once a cell is picked, whether or not it is merged', () => {
    const host = makeHost()
    const ref = { row: 0, col: 0 }
    runRibbonCommand(
      'table-split-cell',
      makeCtx({ tableRange: { sourceId: 'tbl', anchor: ref, focus: ref } }),
      host,
    )
    expect(host.openSplitCells).toHaveBeenCalledTimes(1)
    expect(tableActions.splitTarget).not.toHaveBeenCalled()
  })

  it('Text Direction and Align Text take a known value, and their last row opens the text box options', () => {
    const host = makeHost()
    const ctx = makeCtx({ selectedIds: ['s1'] })
    runRibbonCommand('text-direction', ctx, host, 'vert270')
    runRibbonCommand('text-direction', ctx, host, 'sideways')
    runRibbonCommand('text-anchor', ctx, host, 'middle')
    runRibbonCommand('text-anchor', ctx, host, 'left')
    expect(host.setTextDirection).toHaveBeenCalledTimes(1)
    expect(host.setTextDirection).toHaveBeenCalledWith('vert270')
    expect(host.setTextAnchor).toHaveBeenCalledTimes(1)
    expect(host.setTextAnchor).toHaveBeenCalledWith('middle')
    runRibbonCommand('text-direction', ctx, host, 'options')
    runRibbonCommand('text-anchor', ctx, host, 'options')
    expect(host.openTextBoxOptions).toHaveBeenCalledTimes(2)
    runRibbonCommand('text-direction', makeCtx(), host, 'vert')
    expect(host.setTextDirection).toHaveBeenCalledTimes(1)
  })

  it('View Gridlines toggles from the ribbon', () => {
    const host = makeHost()
    runRibbonCommand('table-view-gridlines', makeCtx(), host)
    expect(host.toggleTableGridlines).toHaveBeenCalledTimes(1)
  })

  it('reports the toggles that are on', () => {
    expect(checkedMenuCommands(makeCtx())).toEqual(['view-normal'])
    expect(
      checkedMenuCommands(
        makeCtx({ viewMode: 'sorter', showRuler: true, showGrid: true, slide: { hidden: true } }),
      ),
    ).toEqual(['view-sorter', 'toggle-ruler', 'toggle-gridlines', 'hide-slide'])
  })

  it('Align to Slide and Align Selected Objects set what align works against, and carry the check mark', () => {
    const setAlignPref = vi.fn()
    const two = makeCtx({ selectedIds: ['a', 'b'], alignTo: 'selection', setAlignPref })
    runMenuCommand('align-to-slide', two, makeHost())
    expect(setAlignPref).toHaveBeenLastCalledWith('slide')
    runMenuCommand('align-selected-objects', two, makeHost())
    expect(setAlignPref).toHaveBeenLastCalledWith('selection')
    expect(checkedMenuCommands(two)).toContain('align-selected-objects')

    // one object can only align to the slide
    setAlignPref.mockClear()
    const one = makeCtx({ selectedIds: ['a'], alignTo: 'slide', setAlignPref })
    runMenuCommand('align-selected-objects', one, makeHost())
    expect(setAlignPref).not.toHaveBeenCalled()
    expect(checkedMenuCommands(one)).toContain('align-to-slide')
    expect(disabledMenuCommands(one)).toContain('align-selected-objects')
    // against the slide even one object can be distributed
    expect(disabledMenuCommands(one)).not.toContain('align-objects:distribute-h')
    expect(checkedMenuCommands(makeCtx())).not.toContain('align-to-slide')
  })

  it('runs the Grid and Guides commands and reports their toggles', () => {
    const ctx = makeCtx({
      toggleSmartGuides: vi.fn(),
      toggleSnapToGrid: vi.fn(),
      addGuide: vi.fn(),
      deleteGuide: vi.fn(),
      smartGuides: true,
      snapToGrid: true,
    })
    const host = makeHost()
    runMenuCommand('toggle-smart-guides', ctx, host)
    runMenuCommand('toggle-snap-to-grid', ctx, host)
    runMenuCommand('grid-options', ctx, host)
    runMenuCommand('add-guide', ctx, host, 'v')
    runMenuCommand('add-guide', ctx, host, 'sideways')
    runMenuCommand('delete-guide', ctx, host, '3')
    runMenuCommand('delete-guide', ctx, host)
    expect(ctx.toggleSmartGuides).toHaveBeenCalledTimes(1)
    expect(ctx.toggleSnapToGrid).toHaveBeenCalledTimes(1)
    expect(host.openGridOptions).toHaveBeenCalledTimes(1)
    expect(ctx.addGuide).toHaveBeenCalledTimes(1)
    expect(ctx.addGuide).toHaveBeenCalledWith('v')
    expect(ctx.deleteGuide).toHaveBeenCalledTimes(1)
    expect(ctx.deleteGuide).toHaveBeenCalledWith(3)
    expect(checkedMenuCommands(ctx)).toEqual(
      expect.arrayContaining(['toggle-smart-guides', 'toggle-snap-to-grid']),
    )
  })

  it('Lock and the two Reorder commands run only when they have something to act on', async () => {
    const host = makeHost()
    const ctx = makeCtx({ selectedIds: ['a'] })
    runMenuCommand('toggle-lock', ctx, host)
    runMenuCommand('reorder-objects', ctx, host)
    runMenuCommand('reorder-overlapping-objects', ctx, host)
    await Promise.resolve()
    expect(arrangeActions.toggleLock).not.toHaveBeenCalled()
    expect(host.openReorder).not.toHaveBeenCalled()
    expect(disabledMenuCommands(ctx)).toEqual(
      expect.arrayContaining(['toggle-lock', 'reorder-objects', 'reorder-overlapping-objects']),
    )

    vi.mocked(arrangeActions.lockTargets).mockReturnValue([{ sourceId: 'a' }] as never)
    vi.mocked(arrangeActions.canReorderObjects).mockReturnValue(true)
    vi.mocked(arrangeActions.canReorderOverlapping).mockReturnValue(true)
    const committed = makeCtx({ selectedIds: ['a2'] })
    vi.mocked(host.actionCtx).mockReturnValue(committed)
    runMenuCommand('toggle-lock', ctx, host)
    runMenuCommand('reorder-objects', ctx, host)
    await new Promise((done) => setTimeout(done, 0))
    // the lock reads the slide and selection as they are after the text edit commits
    expect(arrangeActions.toggleLock).toHaveBeenCalledWith(committed, undefined)
    // a mixed selection says which way
    runMenuCommand('toggle-lock', ctx, host, 'unlock')
    await new Promise((done) => setTimeout(done, 0))
    expect(arrangeActions.toggleLock).toHaveBeenLastCalledWith(committed, false)
    runMenuCommand('toggle-lock', ctx, host, 'lock')
    await new Promise((done) => setTimeout(done, 0))
    expect(arrangeActions.toggleLock).toHaveBeenLastCalledWith(committed, true)
    expect(host.openReorder).toHaveBeenLastCalledWith(false)
    runMenuCommand('reorder-overlapping-objects', ctx, host)
    await new Promise((done) => setTimeout(done, 0))
    expect(host.openReorder).toHaveBeenLastCalledWith(true)
    vi.mocked(arrangeActions.lockTargets).mockReturnValue([])
    vi.mocked(arrangeActions.canReorderObjects).mockReturnValue(false)
    vi.mocked(arrangeActions.canReorderOverlapping).mockReturnValue(false)
  })

  it('Move and Rename need a file on disk; Properties opens for any deck', () => {
    const host = makeHost()
    const untitled = makeCtx({ path: null })
    runMenuCommand('file-move', untitled, host)
    runMenuCommand('file-rename', untitled, host)
    runMenuCommand('properties', untitled, host)
    expect(host.moveFile).not.toHaveBeenCalled()
    expect(host.openRename).not.toHaveBeenCalled()
    expect(host.openProperties).toHaveBeenCalledTimes(1)
    expect(disabledMenuCommands(untitled)).toEqual(
      expect.arrayContaining(['file-move', 'file-rename']),
    )

    const saved = makeCtx({ path: '/tmp/deck.pptx' })
    runMenuCommand('file-move', saved, host)
    runMenuCommand('file-rename', saved, host)
    expect(host.moveFile).toHaveBeenCalledTimes(1)
    expect(host.openRename).toHaveBeenCalledTimes(1)
    expect(disabledMenuCommands(saved)).not.toContain('file-rename')
  })

  it('Always Open Read-Only toggles through the host and carries the check mark', () => {
    const host = makeHost()
    runMenuCommand('always-read-only', makeCtx(), host)
    expect(host.toggleReadOnlyRecommended).toHaveBeenCalledTimes(1)
    expect(checkedMenuCommands(makeCtx())).not.toContain('always-read-only')
    expect(checkedMenuCommands(makeCtx({ readOnlyRecommended: true }))).toContain(
      'always-read-only',
    )
  })

  it('a deck opened read-only runs no editing command, and still starts a show', () => {
    const host = makeHost()
    const locked = makeCtx({ readOnly: true, selectedIds: ['a'], path: '/tmp/deck.pptx' })
    for (const id of ['always-read-only', 'thesaurus', 'proofing-language', 'new-slide'] as const)
      runMenuCommand(id, locked, host)
    expect(host.toggleReadOnlyRecommended).not.toHaveBeenCalled()
    expect(host.openThesaurus).not.toHaveBeenCalled()
    expect(host.openProofingLanguage).not.toHaveBeenCalled()
    expect(slideActions.addSlide).not.toHaveBeenCalled()
    expect(disabledMenuCommands(locked)).toEqual(
      expect.arrayContaining([
        'always-read-only',
        'proofing-language',
        'new-slide',
        'bring-to-front',
      ]),
    )
    runMenuCommand('slide-master', locked, host)
    expect(host.enterMasterView).not.toHaveBeenCalled()
    expect(disabledMenuCommands(locked)).toEqual(
      expect.arrayContaining(['slide-master', 'handout-master', 'notes-master']),
    )
    runMenuCommand('play-from-start', locked, host, undefined, false)
    expect(showActions.startSlideShow).toHaveBeenCalledTimes(1)
    runMenuCommand('properties', locked, host)
    expect(host.openProperties).toHaveBeenCalledTimes(1)
  })

  it('the Tools commands open their dialogs; Set Proofing Language opens with or without a selection', () => {
    const host = makeHost()
    for (const id of [
      'thesaurus',
      'translate',
      'autocorrect-options',
      'proofing-language',
    ] as const)
      runMenuCommand(id, makeCtx(), host)
    expect(host.openThesaurus).toHaveBeenCalledTimes(1)
    expect(host.openTranslate).toHaveBeenCalledTimes(1)
    expect(host.openAutoCorrect).toHaveBeenCalledTimes(1)
    // nothing picked: the dialog marks the slide or the document
    expect(host.openProofingLanguage).toHaveBeenCalledTimes(1)
    expect(disabledMenuCommands(makeCtx())).not.toContain('proofing-language')

    runMenuCommand('proofing-language', makeCtx({ selectedIds: ['a'] }), host)
    runMenuCommand('proofing-language', makeCtx({ editing: { sourceId: 'a' } }), host)
    expect(host.openProofingLanguage).toHaveBeenCalledTimes(3)
    expect(disabledMenuCommands(makeCtx({ editing: { sourceId: 'a' } }))).not.toContain(
      'proofing-language',
    )
  })

  it('opens Font, Paragraph and Columns for selected objects or the text being edited, not for nothing', () => {
    const host = makeHost()
    for (const id of ['font-dialog', 'paragraph-dialog', 'columns-dialog'] as const)
      runMenuCommand(id, makeCtx(), host)
    expect(host.openFontDialog).not.toHaveBeenCalled()
    expect(host.openParagraphDialog).not.toHaveBeenCalled()
    expect(host.openColumnsDialog).not.toHaveBeenCalled()

    const selected = makeCtx({ selectedIds: ['a'] })
    runMenuCommand('font-dialog', selected, host)
    runMenuCommand('paragraph-dialog', selected, host)
    runMenuCommand('columns-dialog', selected, host)
    expect(host.openFontDialog).toHaveBeenCalledTimes(1)
    expect(host.openParagraphDialog).toHaveBeenCalledTimes(1)
    expect(host.openColumnsDialog).toHaveBeenCalledTimes(1)

    // the chord typed in the text editor belongs to that text
    const editor = document.createElement('div')
    editor.className = 'slide-text-editor'
    editor.tabIndex = 0
    Object.defineProperty(editor, 'isContentEditable', { value: true })
    document.body.append(editor)
    editor.focus()
    runMenuCommand('font-dialog', makeCtx({ editing: { sourceId: 'a' } }), host)
    expect(host.openFontDialog).toHaveBeenCalledTimes(2)
  })

  it('sets the column count the ribbon pick stands for, and nothing for a count out of range', () => {
    const host = makeHost()
    const ctx = makeCtx({ selectedIds: ['a'] })
    runRibbonCommand('columns', ctx, host, '2')
    expect(host.setColumns).toHaveBeenCalledWith(2)
    for (const bad of ['0', '17', '1.5', 'two', undefined])
      runRibbonCommand('columns', ctx, host, bad)
    expect(host.setColumns).toHaveBeenCalledTimes(1)
  })

  describe('what the menu bar greys out', () => {
    const off = (over: Record<string, unknown> = {}) => new Set(disabledMenuCommands(makeCtx(over)))

    it('while a shape or a cell is being typed in: the commands that act on the object itself', () => {
      const selected = { selectedIds: ['a'] }
      const idle = off(selected)
      for (const over of [{ editing: { sourceId: 'a' } }, { editingCell: { sourceId: 'a' } }]) {
        const typing = off({ ...selected, ...over })
        for (const id of ['clear', 'duplicate', 'bring-to-front', 'rotate-left', 'regroup']) {
          expect(typing.has(id), id).toBe(true)
        }
        for (const id of ['font-dialog', 'new-slide', 'find', 'paste', 'undo'])
          expect(typing.has(id), id).toBe(false)
      }
      for (const id of ['clear', 'duplicate', 'bring-to-front', 'rotate-left'])
        expect(idle.has(id), id).toBe(false)
    })

    it('while typing: every pick of Rotate or Flip, so the submenu title greys with them', () => {
      const nodes: readonly MenuNode[] = MENU_LAYOUT.flatMap(
        (top): readonly MenuNode[] => top.items,
      )
      const rotate = nodes.find(
        (node) =>
          typeof node === 'object' && 'submenu' in node && node.submenu === 'menuRotateOrFlip',
      ) as { items: readonly MenuNode[] }
      const picks = rotate.items.flatMap((node) =>
        node === '---' ? [] : [typeof node === 'string' ? { cmd: node } : (node as MenuPick)],
      )
      expect(picks.length).toBeGreaterThan(4)
      const item = (pick: MenuPick) => ({ id: menuItemId(pick.cmd, pick.payload), enabled: true })
      const greyed = (over: Record<string, unknown>) => {
        const title = { enabled: true, submenu: { items: picks.map(item) } }
        const menu = [{ enabled: true, submenu: { items: [title] } }]
        applyMenuEnabled(menu, { checked: [], disabled: disabledMenuCommands(makeCtx(over)) })
        return !title.enabled
      }
      expect(greyed({ selectedIds: ['a'], editing: { sourceId: 'a' } })).toBe(true)
      expect(greyed({})).toBe(true)
      expect(greyed({ selectedIds: ['a'] })).toBe(false)
      // Format Object itself stays: the text being typed has a pane too
      expect(off({ selectedIds: ['a'], editing: { sourceId: 'a' } }).has('format-object')).toBe(
        false,
      )
    })

    it('with nothing selected: the commands that act on objects, not the ones that act on the deck', () => {
      const d = off()
      for (const id of [
        'clear',
        'duplicate',
        'bring-to-front',
        'group',
        'ungroup',
        'regroup',
        'crop',
        'font-dialog',
        'paragraph-dialog',
        'columns-dialog',
      ])
        expect(d.has(id), id).toBe(true)
      // text being typed is something to format
      const typing = off({ editing: { sourceId: 'a' } })
      for (const id of ['font-dialog', 'paragraph-dialog', 'columns-dialog'])
        expect(typing.has(id), id).toBe(false)
      for (const id of [
        'new-slide',
        'find',
        'insert-picture',
        'save',
        'undo',
        'paste',
        'view-sorter',
      ])
        expect(d.has(id), id).toBe(false)
    })

    it('with one shape selected: order and rotate work, Group, Ungroup, Crop and Distribute do not', () => {
      const shape = { sourceId: 's1', type: 'shape' }
      const d = off({ selectedIds: ['s1'], selectedNode: shape, slide: { nodes: [shape] } })
      for (const id of ['bring-to-front', 'rotate-left', 'duplicate', 'align-objects'])
        expect(d.has(id), id).toBe(false)
      for (const id of ['group', 'ungroup', 'crop', 'align-objects:distribute-h'])
        expect(d.has(id), id).toBe(true)
    })

    it('Group takes two or more shapes, pictures, charts or embedded objects, no table; Ungroup one group; Crop one picture', () => {
      const nodes = [
        { sourceId: 'a', type: 'shape' },
        { sourceId: 'b', type: 'text' },
        { sourceId: 'c', type: 'picture' },
        { sourceId: 't', type: 'table' },
        { sourceId: 'g', type: 'group' },
        { sourceId: 'ch', type: 'chart' },
        { sourceId: 'ole', type: 'picture', ole: true },
        { sourceId: 'chip', type: 'placeholder-chip', kind: 'ole' },
        { sourceId: 'funnel', type: 'chart' },
        { sourceId: 'model', type: 'picture', model3d: { ax: 0, ay: 0, az: 0 }, noGroup: true },
        { sourceId: 'locked', type: 'shape', locked: true },
      ]
      for (const id of ['ch', 'ole', 'chip', 'funnel'])
        expect(off({ selectedIds: ['a', id], slide: { nodes } }).has('group')).toBe(false)
      for (const id of ['model', 'locked', 'g'])
        expect(off({ selectedIds: ['a', id], slide: { nodes } }).has('group')).toBe(true)
      const three = off({ selectedIds: ['a', 'b', 'c'], slide: { nodes } })
      expect(three.has('group')).toBe(false)
      expect(three.has('align-objects:distribute-v')).toBe(false)
      expect(off({ selectedIds: ['a', 't'], slide: { nodes } }).has('group')).toBe(true)
      expect(
        off({ selectedIds: ['g'], selectedNode: nodes[4], slide: { nodes } }).has('ungroup'),
      ).toBe(false)
      expect(
        off({ selectedIds: ['c'], selectedNode: nodes[2], slide: { nodes } }).has('crop'),
      ).toBe(false)
    })

    it('Paste Special needs something on the clipboard', () => {
      expect(off().has('paste-special')).toBe(true)
      expect(off({ hasClipboard: true }).has('paste-special')).toBe(false)
      expect(off().has('paste-match-formatting')).toBe(false)
    })

    it('Animation Painter needs one selected object that has animations, or a painter to put down', () => {
      const animations = [{ sourceId: 'a', effect: 'fade' }]
      expect(off({ animations }).has('animation-painter')).toBe(true)
      expect(off({ animations, selectedIds: ['b'] }).has('animation-painter')).toBe(true)
      expect(off({ animations, selectedIds: ['a', 'b'] }).has('animation-painter')).toBe(true)
      expect(off({ animations, selectedIds: ['a'] }).has('animation-painter')).toBe(false)
      expect(off({ animPainter: animations }).has('animation-painter')).toBe(false)
    })

    it('Regroup follows the pieces an ungroup left behind', () => {
      expect(off().has('regroup')).toBe(true)
      vi.mocked(arrangeActions.regroupCandidates).mockReturnValueOnce(['a', 'b'])
      expect(off().has('regroup')).toBe(false)
    })

    it('the section commands need the current slide to be in a section', () => {
      expect(off().has('rename-section')).toBe(true)
      const inSection = off({ sections: [{ id: 'sec1', name: 'One', slideIndices: [0, 1, 2] }] })
      expect(inSection.has('rename-section')).toBe(false)
      expect(inSection.has('remove-section')).toBe(false)
    })

    it('reading view and a crop leave only what does not edit the deck; the master view only Save', () => {
      const reading = off({ viewMode: 'reading' })
      expect(reading.has('new-slide')).toBe(true)
      expect(reading.has('view-normal')).toBe(false)
      expect(off({ cropTarget: { sourceId: 'p' } }).has('insert-picture')).toBe(true)
      const master = off({ masterItems: [] })
      expect(master.has('save')).toBe(false)
      expect(master.has('open')).toBe(true)
      expect(master.has('view-normal')).toBe(true)
      for (const id of ['slide-master', 'handout-master', 'notes-master'])
        expect(master.has(id), id).toBe(false)
    })
  })
})

describe('guide commands', () => {
  it('guide-color hands the guide and the colour over; a malformed pick does nothing', () => {
    const setGuideColor = vi.fn()
    const ctx = { slide: {}, setGuideColor } as unknown as ActionCtx
    const host = {} as CommandHost
    runMenuCommand('guide-color', ctx, host, '3:#ff8800')
    expect(setGuideColor).toHaveBeenCalledWith(3, '#FF8800')
    for (const bad of ['', 'x:#ff8800', '1:red', '1:#ff88'])
      runMenuCommand('guide-color', ctx, host, bad)
    expect(setGuideColor).toHaveBeenCalledTimes(1)
  })

  it('reach the open slide master, and no other master view', () => {
    const addGuide = vi.fn()
    const deleteGuide = vi.fn()
    const host = {} as CommandHost
    const inMaster = (masterView: string) =>
      ({ slide: {}, masterItems: [{}], masterView, addGuide, deleteGuide }) as unknown as ActionCtx
    runMenuCommand('add-guide', inMaster('slide'), host, 'h')
    runMenuCommand('delete-guide', inMaster('slide'), host, '1')
    expect(addGuide).toHaveBeenCalledWith('h')
    expect(deleteGuide).toHaveBeenCalledWith(1)
    runMenuCommand('add-guide', inMaster('notes'), host, 'h')
    runMenuCommand('add-guide', inMaster('handout'), host, 'v')
    expect(addGuide).toHaveBeenCalledTimes(1)
  })
})
