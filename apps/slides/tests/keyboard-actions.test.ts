import { beforeEach, describe, expect, it, vi } from 'vitest'
import { handleGlobalKeydown } from '../src/renderer/keyboard-actions'

// Command chords are the Mac's (⌘ only there; Ctrl elsewhere): the tests that take no
// platform argument are Mac tests, the Windows ones pass 'Win32'
Object.defineProperty(navigator, 'platform', { value: 'MacIntel', configurable: true })
import * as clipboardActions from '../src/renderer/clipboard-actions'
import * as slideActions from '../src/renderer/slide-actions'
import * as showActions from '../src/renderer/show-actions'
import * as fileActions from '../src/renderer/file-actions'
import * as styleActions from '../src/renderer/style-actions'
import * as tableActions from '../src/renderer/table-actions'
import type { ActionCtx } from '../src/renderer/action-context'

vi.mock('../src/renderer/clipboard-actions', () => ({
  copySelected: vi.fn(),
  cutSelected: vi.fn(),
  copySlides: vi.fn(),
  copyFormat: vi.fn(),
  pasteFormat: vi.fn(),
  pasteClipboard: vi.fn(),
  duplicateSelected: vi.fn(),
  deleteSelected: vi.fn(),
}))
vi.mock('../src/renderer/slide-actions', () => ({
  addSlide: vi.fn(),
  cutSlides: vi.fn(),
  deleteSlides: vi.fn(),
}))
vi.mock('../src/renderer/file-actions', () => ({ flushActiveEdit: vi.fn(async () => {}) }))
vi.mock('../src/renderer/arrange-actions', () => ({}))
vi.mock('../src/renderer/show-actions', () => ({ startSlideShow: vi.fn() }))
vi.mock('../src/renderer/table-actions', () => ({ clearTarget: vi.fn(), tabPick: vi.fn() }))
vi.mock('../src/renderer/style-actions', () => ({
  onAlign: vi.fn(),
  onFontSizeStep: vi.fn(),
  onTextToggle: vi.fn(),
}))

function makeCtx(over: Record<string, unknown> = {}): ActionCtx {
  return {
    slideShow: false,
    presenter: false,
    editing: null,
    selectedIds: [],
    slide: { nodes: [] },
    slides: [{}],
    current: 0,
    selectedSlides: [0],
    setSelectedSlides: vi.fn(),
    masterItems: null,
    inkTool: 'select',
    viewMode: 'normal',
    brushMode: null,
    enteredGroupId: null,
    overlayOpen: false,
    findNodeCtx: () => null,
    flushNotes: vi.fn(async () => {}),
    ...over,
  } as unknown as ActionCtx
}

function keydown(key: string, init: KeyboardEventInit = {}): KeyboardEvent {
  return new KeyboardEvent('keydown', { key, metaKey: true, cancelable: true, ...init })
}

/** Mounts a focusable thumbnail rail (or sorter grid) and puts keyboard focus on it */
function focusRail(cls: 'slide-list' | 'outline-pane' | 'sorter-view' = 'slide-list'): HTMLElement {
  const rail = document.createElement('div')
  rail.className = cls
  rail.tabIndex = 0
  document.body.appendChild(rail)
  rail.focus()
  return rail
}

function selectText(): void {
  const div = document.createElement('div')
  div.textContent = 'answer from the AI panel'
  document.body.appendChild(div)
  const range = document.createRange()
  range.selectNodeContents(div)
  const sel = window.getSelection()!
  sel.removeAllRanges()
  sel.addRange(range)
}

describe('AI composer history shortcuts', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
  })

  it.each([
    ['Ctrl+Shift+Z', 'Z', true],
    ['Ctrl+Y', 'y', false],
  ])('routes %s to deck redo while the cleared composer is untouched', (_label, key, shiftKey) => {
    const textarea = document.createElement('textarea')
    textarea.dataset.slidesAiInput = 'true'
    textarea.dataset.deckUndoReady = 'true'
    document.body.appendChild(textarea)
    textarea.focus()
    const redo = vi.fn(async () => {})
    const ctx = makeCtx({ redo })
    textarea.addEventListener('keydown', (event) => handleGlobalKeydown(ctx, event, 'Win32'))
    const event = keydown(key, { metaKey: false, ctrlKey: true, shiftKey })

    textarea.dispatchEvent(event)

    expect(event.defaultPrevented).toBe(true)
    expect(redo).toHaveBeenCalledOnce()
  })

  it.each([
    ['Ctrl+Shift+Z', 'Z', true],
    ['Ctrl+Y', 'y', false],
  ])('preserves native %s after the composer is edited', (_label, key, shiftKey) => {
    const textarea = document.createElement('textarea')
    textarea.dataset.slidesAiInput = 'true'
    textarea.dataset.deckUndoReady = 'false'
    document.body.appendChild(textarea)
    textarea.focus()
    const redo = vi.fn(async () => {})
    const ctx = makeCtx({ redo })
    textarea.addEventListener('keydown', (event) => handleGlobalKeydown(ctx, event, 'Win32'))
    const event = keydown(key, { metaKey: false, ctrlKey: true, shiftKey })

    textarea.dispatchEvent(event)

    expect(event.defaultPrevented).toBe(false)
    expect(redo).not.toHaveBeenCalled()
  })
})

describe('slide show shortcuts', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
  })

  it('starts from the current slide with Command+Enter on macOS', () => {
    const ctx = makeCtx({ current: 2, slides: [{}, {}, {}] })
    const e = keydown('Enter')

    handleGlobalKeydown(ctx, e, 'MacIntel')

    expect(e.defaultPrevented).toBe(true)
    expect(showActions.startSlideShow).toHaveBeenCalledWith(ctx, false)
  })

  it('starts from the current slide with Shift+F5 on Windows', () => {
    const ctx = makeCtx({ current: 2, slides: [{}, {}, {}] })
    const e = keydown('F5', { metaKey: false, shiftKey: true })

    handleGlobalKeydown(ctx, e, 'Win32')

    expect(e.defaultPrevented).toBe(true)
    expect(showActions.startSlideShow).toHaveBeenCalledWith(ctx, false)
  })

  it('does not repurpose Ctrl+Enter on Windows', () => {
    const ctx = makeCtx()
    const e = keydown('Enter', { metaKey: false, ctrlKey: true })

    handleGlobalKeydown(ctx, e, 'Win32')

    expect(e.defaultPrevented).toBe(false)
    expect(showActions.startSlideShow).not.toHaveBeenCalled()
  })

  it('does not start a show from a text field on macOS', () => {
    const input = document.createElement('textarea')
    document.body.appendChild(input)
    input.focus()
    const ctx = makeCtx()
    const e = keydown('Enter')

    handleGlobalKeydown(ctx, e, 'MacIntel')

    expect(e.defaultPrevented).toBe(false)
    expect(showActions.startSlideShow).not.toHaveBeenCalled()
  })

  it('starts the show from the text being typed, though the editor took the key to commit', () => {
    const editor = document.createElement('div')
    editor.className = 'slide-text-editor'
    editor.tabIndex = 0
    document.body.appendChild(editor)
    editor.focus()
    const ctx = makeCtx({ editing: { sourceId: 'a' } })
    const e = keydown('Enter')
    e.preventDefault()

    handleGlobalKeydown(ctx, e, 'MacIntel')

    expect(showActions.startSlideShow).toHaveBeenCalledWith(ctx, false)
  })

  it('starts the show from a SmartArt item being edited in place', () => {
    const item = document.createElement('textarea')
    item.className = 'smartart-inline-edit'
    document.body.appendChild(item)
    item.focus()
    const ctx = makeCtx()
    const e = keydown('Enter')

    handleGlobalKeydown(ctx, e, 'MacIntel')

    expect(e.defaultPrevented).toBe(true)
    expect(showActions.startSlideShow).toHaveBeenCalledWith(ctx, false)
  })

  it('does not start a show when another handler consumed Enter', () => {
    const ctx = makeCtx()
    const e = keydown('Enter')
    e.preventDefault()

    handleGlobalKeydown(ctx, e, 'MacIntel')

    expect(showActions.startSlideShow).not.toHaveBeenCalled()
  })

  it('does not start a show while confirming a crop', () => {
    const ctx = makeCtx({ cropTarget: {} })
    const e = keydown('Enter')

    handleGlobalKeydown(ctx, e, 'MacIntel')

    expect(e.defaultPrevented).toBe(false)
    expect(showActions.startSlideShow).not.toHaveBeenCalled()
  })
})

describe('copy shortcuts with a DOM text selection', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
    window.getSelection()?.removeAllRanges()
  })

  it('does not hijack ⌘C for the slide clipboard when nothing is selected on canvas', () => {
    selectText()
    const e = keydown('c')
    handleGlobalKeydown(makeCtx(), e)
    expect(e.defaultPrevented).toBe(false)
    expect(clipboardActions.copySlides).not.toHaveBeenCalled()
  })

  it('does not hijack ⌘C/⌘X for the element clipboard when shapes are selected', () => {
    selectText()
    const ctx = makeCtx({ selectedIds: ['s1'] })
    const c = keydown('c')
    handleGlobalKeydown(ctx, c)
    const x = keydown('x')
    handleGlobalKeydown(ctx, x)
    expect(c.defaultPrevented).toBe(false)
    expect(x.defaultPrevented).toBe(false)
    expect(clipboardActions.copySelected).not.toHaveBeenCalled()
    expect(clipboardActions.cutSelected).not.toHaveBeenCalled()
  })

  it('still copies the current slide / selection when the selection is collapsed', () => {
    focusRail()
    const noSel = keydown('c')
    handleGlobalKeydown(makeCtx(), noSel)
    expect(noSel.defaultPrevented).toBe(true)
    expect(clipboardActions.copySlides).toHaveBeenCalledTimes(1)

    const withSel = keydown('x')
    handleGlobalKeydown(makeCtx({ selectedIds: ['s1'] }), withSel)
    expect(withSel.defaultPrevented).toBe(true)
    expect(clipboardActions.cutSelected).toHaveBeenCalledTimes(1)
  })

  it('keeps non-copy shortcuts unaffected by a text selection', () => {
    selectText()
    const del = new KeyboardEvent('keydown', { key: 'Delete', cancelable: true })
    handleGlobalKeydown(makeCtx({ selectedIds: ['s1'] }), del)
    expect(del.defaultPrevented).toBe(true)
    expect(clipboardActions.deleteSelected).toHaveBeenCalledTimes(1)
  })

  it('does not hijack ⌘X for slide cut while text is selected', () => {
    focusRail()
    selectText()
    const cut = keydown('x')
    handleGlobalKeydown(makeCtx(), cut)
    expect(cut.defaultPrevented).toBe(false)
    expect(slideActions.cutSlides).not.toHaveBeenCalled()
  })
})

describe('Delete/Backspace on the thumbnail pane', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
    window.getSelection()?.removeAllRanges()
  })

  const plain = (key: string) => new KeyboardEvent('keydown', { key, cancelable: true })

  it('deletes the current slide when the rail has focus and nothing is selected', () => {
    focusRail()
    const ctx = makeCtx({ current: 1, slides: [{}, {}], selectedSlides: [1] })
    const e = plain('Backspace')
    handleGlobalKeydown(ctx, e)
    expect(e.defaultPrevented).toBe(true)
    expect(slideActions.deleteSlides).toHaveBeenCalledWith(ctx, [1])
  })

  it('deletes every selected slide of a multi-selection', () => {
    focusRail()
    const ctx = makeCtx({ current: 1, slides: [{}, {}, {}, {}], selectedSlides: [1, 3] })
    const e = plain('Delete')
    handleGlobalKeydown(ctx, e)
    expect(e.defaultPrevented).toBe(true)
    expect(slideActions.deleteSlides).toHaveBeenCalledWith(ctx, [1, 3])
  })

  it('also deletes in the slide sorter view', () => {
    focusRail('sorter-view')
    const e = plain('Delete')
    handleGlobalKeydown(makeCtx({ viewMode: 'sorter' }), e)
    expect(slideActions.deleteSlides).toHaveBeenCalledTimes(1)
  })

  it('also deletes from the outline pane, but not while typing in a field inside it', () => {
    const pane = focusRail('outline-pane')
    const e = plain('Delete')
    handleGlobalKeydown(makeCtx({ viewMode: 'outline' }), e)
    expect(e.defaultPrevented).toBe(true)
    expect(slideActions.deleteSlides).toHaveBeenCalledTimes(1)

    const input = document.createElement('input')
    pane.appendChild(input)
    input.focus()
    const typed = plain('Delete')
    handleGlobalKeydown(makeCtx({ viewMode: 'outline' }), typed)
    expect(typed.defaultPrevented).toBe(false)
    expect(slideActions.deleteSlides).toHaveBeenCalledTimes(1)
  })

  it('does nothing with canvas focus (body) and nothing selected', () => {
    const del = plain('Delete')
    handleGlobalKeydown(makeCtx({ current: 1, slides: [{}, {}] }), del)
    const back = plain('Backspace')
    handleGlobalKeydown(makeCtx({ current: 1, slides: [{}, {}] }), back)
    expect(del.defaultPrevented).toBe(false)
    expect(back.defaultPrevented).toBe(false)
    expect(slideActions.deleteSlides).not.toHaveBeenCalled()
  })

  it('cuts/copies the slide only from the rail', () => {
    const cutFromCanvas = keydown('x')
    handleGlobalKeydown(makeCtx(), cutFromCanvas)
    const copyFromCanvas = keydown('c')
    handleGlobalKeydown(makeCtx(), copyFromCanvas)
    expect(cutFromCanvas.defaultPrevented).toBe(false)
    expect(copyFromCanvas.defaultPrevented).toBe(false)
    expect(slideActions.cutSlides).not.toHaveBeenCalled()
    expect(clipboardActions.copySlides).not.toHaveBeenCalled()

    focusRail()
    const ctx = makeCtx({ current: 1, slides: [{}, {}, {}], selectedSlides: [1, 2] })
    const cut = keydown('x')
    handleGlobalKeydown(ctx, cut)
    expect(cut.defaultPrevented).toBe(true)
    expect(slideActions.cutSlides).toHaveBeenCalledWith(ctx, [1, 2])
    const copy = keydown('c')
    handleGlobalKeydown(ctx, copy)
    expect(clipboardActions.copySlides).toHaveBeenCalledWith(ctx, [1, 2])
  })

  it('still switches slides with the arrow keys from the canvas and from the rail', () => {
    const setCurrent = vi.fn()
    const setSelectedSlides = vi.fn()
    const ctx = makeCtx({
      current: 1,
      slides: [{}, {}, {}],
      selectedSlides: [0, 1],
      setCurrent,
      setSelectedSlides,
    })
    const down = plain('ArrowDown')
    handleGlobalKeydown(ctx, down)
    expect(down.defaultPrevented).toBe(true)
    expect(setCurrent).toHaveBeenCalledWith(2)
    expect(setSelectedSlides).toHaveBeenCalledWith([2])

    focusRail()
    const up = plain('ArrowUp')
    handleGlobalKeydown(ctx, up)
    expect(up.defaultPrevented).toBe(true)
    expect(setCurrent).toHaveBeenLastCalledWith(0)
    expect(setSelectedSlides).toHaveBeenLastCalledWith([0])
  })

  it('does not switch slides from a ribbon control', () => {
    const btn = document.createElement('button')
    document.body.appendChild(btn)
    btn.focus()
    const setCurrent = vi.fn()
    const e = plain('ArrowDown')
    handleGlobalKeydown(makeCtx({ slides: [{}, {}], setCurrent }), e)
    expect(e.defaultPrevented).toBe(false)
    expect(setCurrent).not.toHaveBeenCalled()
  })

  it('does nothing while an ink tool is active', () => {
    focusRail()
    const e = plain('Delete')
    handleGlobalKeydown(makeCtx({ inkTool: 'pen' }), e)
    expect(e.defaultPrevented).toBe(false)
    expect(slideActions.deleteSlides).not.toHaveBeenCalled()
  })

  it('does nothing in reading view', () => {
    focusRail()
    const e = plain('Backspace')
    handleGlobalKeydown(makeCtx({ viewMode: 'reading' }), e)
    expect(e.defaultPrevented).toBe(false)
    expect(slideActions.deleteSlides).not.toHaveBeenCalled()
  })

  it('leaves the key to a plain-DOM text selection', () => {
    focusRail()
    selectText()
    const e = plain('Delete')
    handleGlobalKeydown(makeCtx(), e)
    expect(e.defaultPrevented).toBe(false)
    expect(slideActions.deleteSlides).not.toHaveBeenCalled()
  })

  it('does not fire from master view or with modifiers', () => {
    focusRail()
    const master = plain('Delete')
    handleGlobalKeydown(makeCtx({ masterItems: [] }), master)
    const alt = new KeyboardEvent('keydown', { key: 'Backspace', altKey: true, cancelable: true })
    handleGlobalKeydown(makeCtx(), alt)
    expect(slideActions.deleteSlides).not.toHaveBeenCalled()
  })
})

describe('Delete with effects selected in the Animation Pane and no shape selected', () => {
  const plain = (key: string) => new KeyboardEvent('keydown', { key, cancelable: true })
  const setAnimations = vi.fn()
  const fade = { sourceId: 'a', targetName: 'a', effect: 'fade', trigger: 'onClick' }
  const rowsCtx = (over: Record<string, unknown> = {}) =>
    makeCtx({
      animations: [fade, fade, fade],
      selAnims: [1, 2],
      animSelectionShown: true,
      setSelAnims: vi.fn(),
      setAnimations: vi.fn(),
      setDirty: vi.fn(),
      ...over,
    })
  const kept = () => setAnimations.mock.calls.map((c) => c[0].items.length)

  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
    window.getSelection()?.removeAllRanges()
    setAnimations.mockReset().mockResolvedValue(true)
    ;(window as unknown as { slidesApi: unknown }).slidesApi = {
      setAnimations,
      getAnimations: vi.fn().mockResolvedValue([]),
    }
  })

  it('takes the selected effects, wherever the focus is outside a field', () => {
    for (const key of ['Delete', 'Backspace']) {
      const ctx = rowsCtx()
      const e = plain(key)
      handleGlobalKeydown(ctx, e)
      expect(e.defaultPrevented).toBe(true)
      expect(ctx.setSelAnims).toHaveBeenCalledWith([0])
    }
    expect(kept()).toEqual([1, 1])
    expect(clipboardActions.deleteSelected).not.toHaveBeenCalled()
  })

  it('belongs to the slides with the thumbnail pane focused, and to the shapes when one is selected', () => {
    focusRail()
    const rail = rowsCtx()
    handleGlobalKeydown(rail, plain('Delete'))
    expect(slideActions.deleteSlides).toHaveBeenCalledTimes(1)
    document.body.innerHTML = ''
    const shape = rowsCtx({ selectedIds: ['a'] })
    handleGlobalKeydown(shape, plain('Delete'))
    expect(clipboardActions.deleteSelected).toHaveBeenCalledWith(shape)
    expect(setAnimations).not.toHaveBeenCalled()
  })

  it('takes nothing with the Animations tab and the pane both closed, under a dialog, with a modifier, or with an ink tool', () => {
    for (const over of [
      { animSelectionShown: false },
      { inkTool: 'pen' },
      { overlayOpen: true },
      { selAnims: [] },
    ]) {
      const e = plain('Delete')
      handleGlobalKeydown(rowsCtx(over), e)
      expect(e.defaultPrevented).toBe(false)
    }
    const alt = new KeyboardEvent('keydown', { key: 'Delete', altKey: true, cancelable: true })
    handleGlobalKeydown(rowsCtx(), alt)
    expect(setAnimations).not.toHaveBeenCalled()
  })
})

describe('Home/End and select-all on the thumbnail pane', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
  })

  const plain = (key: string, init: KeyboardEventInit = {}) =>
    new KeyboardEvent('keydown', { key, cancelable: true, ...init })
  const railCtx = (over: Record<string, unknown> = {}) =>
    makeCtx({
      current: 2,
      slides: [{}, {}, {}, {}, {}],
      selectedSlides: [2],
      setCurrent: vi.fn(),
      setSelectedSlides: vi.fn(),
      setSelectedIds: vi.fn(),
      ...over,
    })

  it('Home / End jump to the first / last slide as a single selection', () => {
    focusRail()
    const ctx = railCtx()
    const home = plain('Home')
    handleGlobalKeydown(ctx, home)
    expect(home.defaultPrevented).toBe(true)
    expect(ctx.setCurrent).toHaveBeenCalledWith(0)
    expect(ctx.setSelectedSlides).toHaveBeenCalledWith([0])

    const end = plain('End')
    handleGlobalKeydown(ctx, end)
    expect(ctx.setCurrent).toHaveBeenLastCalledWith(4)
    expect(ctx.setSelectedSlides).toHaveBeenLastCalledWith([4])
  })

  it('Shift+End / Shift+Home extend the range from the anchor without moving it', () => {
    focusRail('sorter-view')
    const ctx = railCtx({ viewMode: 'sorter' })
    const end = plain('End', { shiftKey: true })
    handleGlobalKeydown(ctx, end)
    expect(end.defaultPrevented).toBe(true)
    expect(ctx.setSelectedSlides).toHaveBeenCalledWith([2, 3, 4])
    handleGlobalKeydown(ctx, plain('Home', { shiftKey: true }))
    expect(ctx.setSelectedSlides).toHaveBeenLastCalledWith([0, 1, 2])
    expect(ctx.setCurrent).not.toHaveBeenCalled()
  })

  it('ignores Home/End from the canvas and from a ribbon control', () => {
    const fromCanvas = plain('End')
    const ctx = railCtx()
    handleGlobalKeydown(ctx, fromCanvas)
    const btn = document.createElement('button')
    document.body.appendChild(btn)
    btn.focus()
    const fromRibbon = plain('Home')
    handleGlobalKeydown(ctx, fromRibbon)
    expect(fromCanvas.defaultPrevented).toBe(false)
    expect(fromRibbon.defaultPrevented).toBe(false)
    expect(ctx.setSelectedSlides).not.toHaveBeenCalled()
  })

  it('Command+A selects every slide with the rail focused, every element otherwise', () => {
    focusRail()
    const ctx = railCtx({ slide: { nodes: [{ sourceId: 'a' }, { sourceId: 'b' }] } })
    const onRail = keydown('a')
    handleGlobalKeydown(ctx, onRail)
    expect(onRail.defaultPrevented).toBe(true)
    expect(ctx.setSelectedSlides).toHaveBeenCalledWith([0, 1, 2, 3, 4])
    expect(ctx.setSelectedIds).not.toHaveBeenCalled()

    document.body.innerHTML = ''
    const onCanvas = keydown('a')
    handleGlobalKeydown(ctx, onCanvas)
    expect(ctx.setSelectedIds).toHaveBeenCalledWith(['a', 'b'])
    expect(ctx.setSelectedSlides).toHaveBeenCalledTimes(1)
  })
})

describe('arrow-key nudge', () => {
  const boxes: Record<string, { x: number; y: number; w: number; h: number; rotationDeg: number }> =
    {
      a: { x: 10, y: 20, w: 100, h: 50, rotationDeg: 0 },
      b: { x: 200, y: 40, w: 80, h: 80, rotationDeg: 15 },
      c: { x: 300, y: 300, w: 30, h: 30, rotationDeg: 0 },
    }
  const api = { editTransformMulti: vi.fn() }
  const arrow = (key: string, init: KeyboardEventInit = {}) =>
    new KeyboardEvent('keydown', { key, cancelable: true, ...init })
  const nudgeCtx = (selectedIds: string[], groupOf: Record<string, string> = {}) =>
    makeCtx({
      selectedIds,
      // the selection's right edge is at 330: the next line of an 8 px grid is 6 px on
      gridStepPx: 8,
      zoom: 1,
      findNodeCtx: (id: string) =>
        boxes[id] ? { node: { box: boxes[id] }, groupId: groupOf[id] } : null,
      onTransform: vi.fn(async () => {}),
      applySlide: vi.fn(),
    })

  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
    api.editTransformMulti.mockResolvedValue({ nodes: [] })
    ;(window as unknown as { slidesApi: typeof api }).slidesApi = api
  })

  it('sends a multi-selection as one transform batch and applies the slide once', async () => {
    const ctx = nudgeCtx(['a', 'b', 'c'])
    const e = arrow('ArrowRight')
    handleGlobalKeydown(ctx, e)
    expect(e.defaultPrevented).toBe(true)
    await vi.waitFor(() => expect(ctx.applySlide).toHaveBeenCalledTimes(1))
    expect(api.editTransformMulti).toHaveBeenCalledTimes(1)
    const op = api.editTransformMulti.mock.calls[0]![0]
    expect(op.slideIndex).toBe(0)
    expect(op.items).toEqual([
      { sourceId: 'a', xPx: 16, yPx: 20, wPx: 100, hPx: 50, rotationDeg: 0 },
      { sourceId: 'b', xPx: 206, yPx: 40, wPx: 80, hPx: 80, rotationDeg: 15 },
      { sourceId: 'c', xPx: 306, yPx: 300, wPx: 30, hPx: 30, rotationDeg: 0 },
    ])
    expect(ctx.onTransform).not.toHaveBeenCalled()
    expect(ctx.applySlide).toHaveBeenCalledWith(0, { nodes: [] })
  })

  it('batches a Shift resize too and carries the group id of in-group children', async () => {
    const ctx = nudgeCtx(['a', 'b'], { b: 'grp' })
    handleGlobalKeydown(ctx, arrow('ArrowUp', { shiftKey: true }))
    await vi.waitFor(() => expect(api.editTransformMulti).toHaveBeenCalledTimes(1))
    const items = api.editTransformMulti.mock.calls[0]![0].items
    const rounded = (key: 'hPx' | 'yPx' | 'wPx') =>
      items.map((it: Record<string, number>) => Number(it[key]!.toFixed(6)))
    // Shift+Up: taller about the centre, the width as it was
    expect(rounded('hPx')).toEqual([55, 88])
    expect(rounded('yPx')).toEqual([17.5, 36])
    expect(rounded('wPx')).toEqual([100, 80])
    expect(items[0]).not.toHaveProperty('groupId')
    expect(items[1].groupId).toBe('grp')
  })

  // PowerPoint, two rectangles selected: 540, 300, 100 x 60 and 540, 400, 80 x 40 after
  // Shift+Right are 535, 300, 110 x 60 and 536, 400, 88 x 40; one with Lock aspect ratio on,
  // 400, 420, 100 x 50, becomes 395, 417.5, 110 x 55
  it('Shift+arrow sizes each object about its own centre, both ways only with Lock aspect ratio', async () => {
    const measured = {
      r1: { box: { x: 540, y: 300, w: 100, h: 60, rotationDeg: 0 } },
      r2: { box: { x: 540, y: 400, w: 80, h: 40, rotationDeg: 0 } },
      r3: { box: { x: 400, y: 420, w: 100, h: 50, rotationDeg: 0 }, aspectLocked: true },
      // a picture whose file has no lock list is sized like any shape
      pic: { type: 'picture', box: { x: 0, y: 0, w: 200, h: 100, rotationDeg: 0 } },
    } as Record<string, { box: (typeof boxes)[string] }>
    const ctx = makeCtx({
      selectedIds: Object.keys(measured),
      gridStepPx: 8,
      zoom: 1,
      findNodeCtx: (id: string) => (measured[id] ? { node: measured[id] } : null),
      applySlide: vi.fn(),
    })
    handleGlobalKeydown(ctx, arrow('ArrowRight', { shiftKey: true }))
    await vi.waitFor(() => expect(api.editTransformMulti).toHaveBeenCalledTimes(1))
    const sized = api.editTransformMulti.mock.calls[0]![0].items.map((it: Record<string, number>) =>
      [it.xPx, it.yPx, it.wPx, it.hPx].map((n) => Number(n!.toFixed(4))),
    )
    expect(sized).toEqual([
      [535, 300, 110, 60],
      [536, 400, 88, 40],
      [395, 417.5, 110, 55],
      [-10, 0, 220, 100],
    ])
    // Shift+Down: a tenth shorter, r1 as PowerPoint leaves it
    api.editTransformMulti.mockClear()
    handleGlobalKeydown(ctx, arrow('ArrowDown', { shiftKey: true }))
    await vi.waitFor(() => expect(api.editTransformMulti).toHaveBeenCalledTimes(1))
    const down = api.editTransformMulti.mock.calls[0]![0].items
    expect(Number(down[0].yPx.toFixed(4))).toBe(302.7273)
    expect(Number(down[0].hPx.toFixed(4))).toBe(54.5455)
    expect(down[0].wPx).toBe(100)
    expect([down[2].wPx, down[2].hPx].map((n: number) => Number(n.toFixed(4)))).toEqual([
      90.9091, 45.4545,
    ])
  })

  it('keeps a single element on the per-element transform path', async () => {
    const ctx = nudgeCtx(['b'], { b: 'grp' })
    handleGlobalKeydown(ctx, arrow('ArrowDown'))
    await vi.waitFor(() => expect(ctx.onTransform).toHaveBeenCalledTimes(1))
    expect(ctx.onTransform).toHaveBeenCalledWith(
      'b',
      { x: 200, y: 48, w: 80, h: 80, rotationDeg: 15 },
      undefined,
      'grp',
    )
    expect(api.editTransformMulti).not.toHaveBeenCalled()
  })

  it('ignores ids that are no longer on the slide', async () => {
    const ctx = nudgeCtx(['a', 'gone', 'c'])
    handleGlobalKeydown(ctx, arrow('ArrowLeft'))
    await vi.waitFor(() => expect(api.editTransformMulti).toHaveBeenCalledTimes(1))
    const items = api.editTransformMulti.mock.calls[0]![0].items
    expect(items.map((it: { sourceId: string }) => it.sourceId)).toEqual(['a', 'c'])
  })
})

describe('new slide shortcut', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
  })

  const flush = () => new Promise((r) => setTimeout(r, 0))

  it('adds a slide once with Shift+Command+N on macOS', async () => {
    const ctx = makeCtx()
    const e = keydown('N', { shiftKey: true })
    handleGlobalKeydown(ctx, e, 'MacIntel')
    await flush()
    expect(e.defaultPrevented).toBe(true)
    expect(slideActions.addSlide).toHaveBeenCalledTimes(1)
    expect(slideActions.addSlide).toHaveBeenCalledWith(ctx)
  })

  it('leaves Command+M to the Minimize menu accelerator on macOS', async () => {
    const e = keydown('m')
    handleGlobalKeydown(makeCtx(), e, 'MacIntel')
    await flush()
    expect(e.defaultPrevented).toBe(false)
    expect(slideActions.addSlide).not.toHaveBeenCalled()
  })

  it('adds a slide with Ctrl+M on Windows', async () => {
    const e = keydown('m', { metaKey: false, ctrlKey: true })
    handleGlobalKeydown(makeCtx(), e, 'Win32')
    await flush()
    expect(e.defaultPrevented).toBe(true)
    expect(slideActions.addSlide).toHaveBeenCalledTimes(1)
  })

  it('leaves Shift+Command+F and Shift+Command+D to the menu bar on macOS only', () => {
    const setFindOpen = vi.fn()
    const ctx = () => makeCtx({ selectedIds: ['a'], setFindOpen })
    const macFind = keydown('F', { shiftKey: true })
    const macDuplicate = keydown('D', { shiftKey: true })
    handleGlobalKeydown(ctx(), macFind, 'MacIntel')
    handleGlobalKeydown(ctx(), macDuplicate, 'MacIntel')
    expect(macFind.defaultPrevented).toBe(false)
    expect(macDuplicate.defaultPrevented).toBe(false)
    expect(setFindOpen).not.toHaveBeenCalled()
    expect(clipboardActions.duplicateSelected).not.toHaveBeenCalled()

    const winInit = { metaKey: false, ctrlKey: true, shiftKey: true }
    handleGlobalKeydown(ctx(), keydown('F', winInit), 'Win32')
    handleGlobalKeydown(ctx(), keydown('D', winInit), 'Win32')
    expect(setFindOpen).toHaveBeenCalledWith(true)
    expect(clipboardActions.duplicateSelected).toHaveBeenCalledTimes(1)
  })

  it('also takes Shift+Command+N on macOS but not on Windows', async () => {
    const mac = keydown('N', { shiftKey: true })
    handleGlobalKeydown(makeCtx(), mac, 'MacIntel')
    const win = keydown('N', { metaKey: false, ctrlKey: true, shiftKey: true })
    handleGlobalKeydown(makeCtx(), win, 'Win32')
    await flush()
    expect(mac.defaultPrevented).toBe(true)
    expect(win.defaultPrevented).toBe(false)
    expect(slideActions.addSlide).toHaveBeenCalledTimes(1)
  })

  it('commits the open text edit before adding the slide', async () => {
    const box = document.createElement('div')
    box.contentEditable = 'true'
    document.body.appendChild(box)
    box.focus()
    const ctx = makeCtx({ editing: { sourceId: 't1' } })
    const e = keydown('N', { shiftKey: true })
    handleGlobalKeydown(ctx, e, 'MacIntel')
    await flush()
    expect(e.defaultPrevented).toBe(true)
    expect(fileActions.flushActiveEdit).toHaveBeenCalledWith(ctx)
    expect(slideActions.addSlide).toHaveBeenCalledTimes(1)
  })

  it('flushes the notes draft after the text edit and before the new slide', async () => {
    const notes = document.createElement('textarea')
    document.body.appendChild(notes)
    notes.focus()
    const order: string[] = []
    vi.mocked(fileActions.flushActiveEdit).mockImplementationOnce(async () => {
      order.push('edit')
    })
    const ctx = makeCtx({
      flushNotes: vi.fn(async () => {
        order.push('notes')
      }),
    })
    vi.mocked(slideActions.addSlide).mockImplementationOnce(async () => {
      order.push('slide')
    })
    const e = keydown('N', { shiftKey: true })
    handleGlobalKeydown(ctx, e, 'MacIntel')
    await flush()
    expect(e.defaultPrevented).toBe(true)
    expect(order).toEqual(['edit', 'notes', 'slide'])
  })

  it('is a no-op in slide show, presenter and reading view', async () => {
    for (const over of [{ slideShow: true }, { presenter: true }, { viewMode: 'reading' }]) {
      const e = keydown('N', { shiftKey: true })
      handleGlobalKeydown(makeCtx(over), e, 'MacIntel')
      expect(e.defaultPrevented).toBe(false)
    }
    await flush()
    expect(slideActions.addSlide).not.toHaveBeenCalled()
  })

  it('ignores Shift+M, Alt+M and master view', async () => {
    const ctrl = { metaKey: false, ctrlKey: true }
    handleGlobalKeydown(makeCtx(), keydown('M', { ...ctrl, shiftKey: true }), 'Win32')
    handleGlobalKeydown(makeCtx(), keydown('m', { ...ctrl, altKey: true }), 'Win32')
    handleGlobalKeydown(makeCtx({ masterItems: [] }), keydown('m', ctrl), 'Win32')
    await flush()
    expect(slideActions.addSlide).not.toHaveBeenCalled()
  })
})

describe('arrow-key nudging with a selection', () => {
  function makeNudgeCtx(
    zoom: number,
    nodes: Array<Record<string, unknown>>,
    gridStepPx: number | null = null,
  ) {
    const onTransform = vi.fn()
    const ctx = makeCtx({
      zoom,
      gridStepPx,
      onTransform,
      selectedIds: nodes.map((n) => n.sourceId as string),
      findNodeCtx: (id: string) => {
        const node = nodes.find((n) => n.sourceId === id)
        return node ? { node } : null
      },
    })
    return { ctx, onTransform }
  }

  function square(sourceId = 'a'): Record<string, unknown> {
    return { sourceId, type: 'shape', box: { x: 553.68, y: 200, w: 96, h: 96, rotationDeg: 0 } }
  }

  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
  })

  it('with Snap to Grid on, the first press takes the leading edge to the next grid line and each further one a grid step', () => {
    // an 8 px grid; the right edge starts at 649.68
    const node = square()
    const { ctx, onTransform } = makeNudgeCtx(2, [node], 8)
    const e = keydown('ArrowRight', { metaKey: false })
    handleGlobalKeydown(ctx, e)
    expect(e.defaultPrevented).toBe(true)
    const first = onTransform.mock.calls[0]![1]
    expect(first.x + first.w).toBeCloseTo(656)
    expect(first).toMatchObject({ y: 200, w: 96, h: 96 })

    node.box = first
    handleGlobalKeydown(ctx, keydown('ArrowRight', { metaKey: false }))
    expect(onTransform.mock.calls[1]![1].x).toBeCloseTo(first.x + 8)

    // up leads with the top edge
    handleGlobalKeydown(ctx, keydown('ArrowUp', { metaKey: false }))
    expect(onTransform.mock.calls[2]![1].y).toBeCloseTo(192)
  })

  it('a member of a turned or flipped group goes to the grid line its box on the slide meets next', () => {
    const member = (x: number, group: Record<string, unknown>) => {
      const node = { sourceId: 'm', type: 'shape', box: { x, y: 20, w: 40, h: 30, rotationDeg: 0 } }
      const groups = [{ type: 'group', box: { x: 100, y: 50, w: 200, h: 100, ...group } }]
      const onTransform = vi.fn()
      const ctx = makeCtx({
        zoom: 1,
        gridStepPx: 8,
        onTransform,
        selectedIds: ['m'],
        findNodeCtx: () => ({ node, groupId: 'g', groups }),
      })
      return { ctx, onTransform }
    }
    // a quarter turn: the box stands at 195..235 on the slide, and right there is up in the group
    const turned = member(10, { rotationDeg: 90 })
    handleGlobalKeydown(turned.ctx, keydown('ArrowRight', { metaKey: false }))
    const up = turned.onTransform.mock.calls[0]![1]
    expect(up.x).toBeCloseTo(10)
    expect(up.y).toBeCloseTo(15)

    // mirrored: the box stands at 247..287, and right there is left in the group
    const flipped = member(13, { rotationDeg: 0, flipH: true })
    handleGlobalKeydown(flipped.ctx, keydown('ArrowRight', { metaKey: false }))
    expect(flipped.onTransform.mock.calls[0]![1].x).toBeCloseTo(12)

    // one screen pixel with ⌘, as for any selection
    handleGlobalKeydown(flipped.ctx, keydown('ArrowRight', { metaKey: true }))
    expect(flipped.onTransform.mock.calls[1]![1].x).toBeCloseTo(12)
  })

  it('with Snap to Grid off a press is one screen pixel; ⌘ (Mac) / Ctrl (Windows) is one pixel even with it on', () => {
    const { ctx, onTransform } = makeNudgeCtx(0.8, [square()])
    handleGlobalKeydown(ctx, keydown('ArrowUp', { metaKey: false }))
    expect(onTransform.mock.calls[0]![1].y).toBeCloseTo(200 - 1 / 0.8)

    // PowerPoint for Mac nudges with ⌘: ⌃+arrows belong to Mission Control there
    const mac = makeNudgeCtx(0.8, [square()], 8)
    handleGlobalKeydown(mac.ctx, keydown('ArrowLeft', { metaKey: true }), 'MacIntel')
    expect(mac.onTransform.mock.calls[0]![1].x).toBeCloseTo(553.68 - 1 / 0.8)

    const windows = makeNudgeCtx(0.8, [square()], 8)
    handleGlobalKeydown(
      windows.ctx,
      keydown('ArrowLeft', { ctrlKey: true, metaKey: false }),
      'Win32',
    )
    expect(windows.onTransform.mock.calls[0]![1].x).toBeCloseTo(553.68 - 1 / 0.8)
  })

  it('Shift+Right widens and Shift+Up heightens a shape by a tenth about its centre; Left and Down undo them', () => {
    const node = square()
    const { ctx, onTransform } = makeNudgeCtx(1, [node], 8)
    const after = (key: string) => {
      onTransform.mockClear()
      handleGlobalKeydown(ctx, keydown(key, { metaKey: false, shiftKey: true }))
      return onTransform.mock.calls[0]![1]
    }

    const wider = after('ArrowRight')
    expect(wider.w).toBeCloseTo(105.6)
    expect(wider.x).toBeCloseTo(553.68 - 4.8)
    expect([wider.h, wider.y]).toEqual([96, 200])

    const taller = after('ArrowUp')
    expect(taller.h).toBeCloseTo(105.6)
    expect(taller.y).toBeCloseTo(200 - 4.8)
    expect([taller.w, taller.x]).toEqual([96, 553.68])

    node.box = wider
    const narrow = after('ArrowLeft')
    expect(narrow.w).toBeCloseTo(96)
    expect(narrow.x).toBeCloseTo(553.68)
    node.box = taller
    const short = after('ArrowDown')
    expect(short.h).toBeCloseTo(96)
    expect(short.y).toBeCloseTo(200)
  })

  it('an object with Lock aspect ratio on, as a picture has: any Shift+arrow scales both sides', () => {
    const node = { ...square(), type: 'picture', aspectLocked: true }
    const { ctx, onTransform } = makeNudgeCtx(1, [node], 8)
    handleGlobalKeydown(ctx, keydown('ArrowUp', { metaKey: false, shiftKey: true }))
    const grown = onTransform.mock.calls[0]![1]
    expect(grown.w).toBeCloseTo(105.6)
    expect(grown.h).toBeCloseTo(105.6)
  })

  it('scales every selected element about its own centre, but only moves connectors', () => {
    const line = {
      sourceId: 'b',
      type: 'shape',
      line: {},
      box: { x: 0, y: 0, w: 200, h: 0, rotationDeg: 0 },
    }
    const { ctx, onTransform } = makeNudgeCtx(1, [square('a'), line])

    handleGlobalKeydown(ctx, keydown('ArrowRight', { metaKey: false, shiftKey: true }))
    expect(onTransform).toHaveBeenCalledTimes(1)
    expect(onTransform.mock.calls[0]![0]).toBe('a')

    onTransform.mockClear()
    const editTransformMulti = vi.fn((_op: { items: Array<Record<string, unknown>> }) =>
      Promise.resolve(null),
    )
    ;(
      window as unknown as { slidesApi: { editTransformMulti: typeof editTransformMulti } }
    ).slidesApi = { editTransformMulti }
    handleGlobalKeydown(ctx, keydown('ArrowRight', { metaKey: false }))
    expect(onTransform).not.toHaveBeenCalled()
    expect(editTransformMulti).toHaveBeenCalledTimes(1)
    const items = editTransformMulti.mock.calls[0]![0].items
    expect(items).toHaveLength(2)
    expect(items[1]).toMatchObject({ sourceId: 'b', xPx: 1, wPx: 200 })
  })

  it('Option+arrow turns the object 15 degrees, with Control one degree', () => {
    const { ctx, onTransform } = makeNudgeCtx(1, [square()])
    handleGlobalKeydown(ctx, keydown('ArrowRight', { metaKey: false, altKey: true }))
    expect(onTransform.mock.calls[0]![1].rotationDeg).toBe(15)
    handleGlobalKeydown(ctx, keydown('ArrowRight', { metaKey: false, altKey: true, ctrlKey: true }))
    expect(onTransform.mock.calls[1]![1].rotationDeg).toBe(1)
    handleGlobalKeydown(ctx, keydown('ArrowLeft', { metaKey: false, altKey: true, ctrlKey: true }))
    expect(onTransform.mock.calls[2]![1].rotationDeg).toBe(359)
    handleGlobalKeydown(ctx, keydown('ArrowRight', { metaKey: true, altKey: true }))
    expect(onTransform).toHaveBeenCalledTimes(3)
  })

  it('leaves the caret alone while editing text', () => {
    const { ctx, onTransform } = makeNudgeCtx(1, [square()])
    ctx.editing = { sourceId: 'a' } as ActionCtx['editing']
    const e = keydown('ArrowRight', { metaKey: false })

    handleGlobalKeydown(ctx, e)

    expect(e.defaultPrevented).toBe(false)
    expect(onTransform).not.toHaveBeenCalled()
  })
})

describe('Escape on the canvas', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
  })

  it('clears a plain selection', () => {
    const setSelectedIds = vi.fn()
    const ctx = makeCtx({ selectedIds: ['a', 'b'], setSelectedIds })
    const e = keydown('Escape', { metaKey: false })

    handleGlobalKeydown(ctx, e)

    expect(e.defaultPrevented).toBe(true)
    expect(setSelectedIds).toHaveBeenCalledWith([])
  })

  it('clears the selection from a member of a group in one press, not back to the group', () => {
    const setSelectedIds = vi.fn()
    const setEnteredGroupId = vi.fn()
    const ctx = makeCtx({
      selectedIds: ['child'],
      enteredGroupId: 'grp',
      setSelectedIds,
      setEnteredGroupId,
    })

    handleGlobalKeydown(ctx, keydown('Escape', { metaKey: false }))

    expect(setSelectedIds).toHaveBeenCalledTimes(1)
    expect(setSelectedIds).toHaveBeenCalledWith([])
    expect(setEnteredGroupId).toHaveBeenCalledWith(null)
  })

  it('is a no-op with an empty selection', () => {
    const setSelectedIds = vi.fn()
    const ctx = makeCtx({ setSelectedIds })
    const e = keydown('Escape', { metaKey: false })

    handleGlobalKeydown(ctx, e)

    expect(e.defaultPrevented).toBe(false)
    expect(setSelectedIds).not.toHaveBeenCalled()
  })

  it('leaves text editing to the overlay', () => {
    const setSelectedIds = vi.fn()
    const ctx = makeCtx({ selectedIds: ['a'], editing: { sourceId: 'a' }, setSelectedIds })
    const e = keydown('Escape', { metaKey: false })

    handleGlobalKeydown(ctx, e)

    expect(e.defaultPrevented).toBe(false)
    expect(setSelectedIds).not.toHaveBeenCalled()
  })

  it.each(['context menu', 'media playback overlay', 'crop', 'color picker'])(
    'keeps the selection while an Escape-owning overlay is open (%s)',
    () => {
      const setSelectedIds = vi.fn()
      const ctx = makeCtx({ selectedIds: ['a'], overlayOpen: true, setSelectedIds })
      const e = keydown('Escape', { metaKey: false })

      handleGlobalKeydown(ctx, e)

      expect(e.defaultPrevented).toBe(false)
      expect(setSelectedIds).not.toHaveBeenCalled()
    },
  )

  it('leaves in-group editing untouched while an overlay is open', () => {
    const setSelectedIds = vi.fn()
    const setEnteredGroupId = vi.fn()
    const ctx = makeCtx({
      selectedIds: ['child'],
      enteredGroupId: 'grp',
      overlayOpen: true,
      setSelectedIds,
      setEnteredGroupId,
    })
    const e = keydown('Escape', { metaKey: false })

    handleGlobalKeydown(ctx, e)

    expect(e.defaultPrevented).toBe(false)
    expect(setSelectedIds).not.toHaveBeenCalled()
    expect(setEnteredGroupId).not.toHaveBeenCalled()
  })

  it('leaves the ink tool and format painter alone while an overlay is open', () => {
    const setInkTool = vi.fn()
    const setBrushMode = vi.fn()
    const ctx = makeCtx({
      inkTool: 'pen',
      brushMode: 'continuous',
      overlayOpen: true,
      setInkTool,
      setBrushMode,
    })

    handleGlobalKeydown(ctx, keydown('Escape', { metaKey: false }))

    expect(setInkTool).not.toHaveBeenCalled()
    expect(setBrushMode).not.toHaveBeenCalled()
  })
})

describe('text formatting shortcuts', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
  })

  /** Mounts the text edit overlay's contentEditable and focuses it */
  function focusEditor(): HTMLElement {
    const box = document.createElement('div')
    box.className = 'slide-text-editor'
    box.tabIndex = 0
    box.contentEditable = 'true'
    Object.defineProperty(box, 'isContentEditable', { value: true })
    document.body.appendChild(box)
    box.focus()
    return box
  }

  const noFormatCalls = () => {
    expect(styleActions.onAlign).not.toHaveBeenCalled()
    expect(styleActions.onFontSizeStep).not.toHaveBeenCalled()
    expect(styleActions.onTextToggle).not.toHaveBeenCalled()
  }

  it.each([
    ['l', 'left'],
    ['e', 'center'],
    ['r', 'right'],
    ['j', 'justify'],
  ] as const)('aligns the selected shapes with Command+%s', (key, align) => {
    const ctx = makeCtx({ selectedIds: ['a', 'b'] })
    const e = keydown(key)
    handleGlobalKeydown(ctx, e)
    expect(e.defaultPrevented).toBe(true)
    expect(styleActions.onAlign).toHaveBeenCalledWith(ctx, align)
  })

  it('aligns the caret paragraph while editing and takes Ctrl on Windows', () => {
    focusEditor()
    const ctx = makeCtx({ editing: { sourceId: 'a' }, selectedIds: [] })
    const e = keydown('e', { metaKey: false, ctrlKey: true })
    handleGlobalKeydown(ctx, e, 'Win32')
    expect(e.defaultPrevented).toBe(true)
    expect(styleActions.onAlign).toHaveBeenCalledWith(ctx, 'center')
  })

  it('also works from a table cell edit', () => {
    focusEditor()
    const ctx = makeCtx({ editingCell: { sourceId: 't', row: 0, col: 0 } })
    handleGlobalKeydown(ctx, keydown('r'))
    expect(styleActions.onAlign).toHaveBeenCalledWith(ctx, 'right')
  })

  it('steps the size by one point with Command+] and Command+[', () => {
    const ctx = makeCtx({ selectedIds: ['a'] })
    handleGlobalKeydown(ctx, keydown(']'))
    handleGlobalKeydown(ctx, keydown('['))
    expect(styleActions.onFontSizeStep).toHaveBeenNthCalledWith(1, ctx, { dir: 1, mode: 'point' })
    expect(styleActions.onFontSizeStep).toHaveBeenNthCalledWith(2, ctx, { dir: -1, mode: 'point' })
  })

  it('grows and shrinks along the ladder with Shift+Command+> and <', () => {
    const ctx = makeCtx({ selectedIds: ['a'] })
    const grow = keydown('>', { shiftKey: true })
    handleGlobalKeydown(ctx, grow)
    const shrink = keydown('<', { shiftKey: true })
    handleGlobalKeydown(ctx, shrink)
    expect(grow.defaultPrevented).toBe(true)
    expect(shrink.defaultPrevented).toBe(true)
    expect(styleActions.onFontSizeStep).toHaveBeenNthCalledWith(1, ctx, { dir: 1, mode: 'ladder' })
    expect(styleActions.onFontSizeStep).toHaveBeenNthCalledWith(2, ctx, {
      dir: -1,
      mode: 'ladder',
    })
  })

  it('accepts the unshifted period/comma keys some layouts report with Shift held', () => {
    const ctx = makeCtx({ selectedIds: ['a'] })
    handleGlobalKeydown(ctx, keydown('.', { shiftKey: true }))
    handleGlobalKeydown(ctx, keydown(',', { shiftKey: true }))
    expect(styleActions.onFontSizeStep).toHaveBeenNthCalledWith(1, ctx, { dir: 1, mode: 'ladder' })
    expect(styleActions.onFontSizeStep).toHaveBeenNthCalledWith(2, ctx, {
      dir: -1,
      mode: 'ladder',
    })
  })

  it('does not treat a plain period or comma as a size step', () => {
    handleGlobalKeydown(makeCtx({ selectedIds: ['a'] }), keydown('.'))
    handleGlobalKeydown(makeCtx({ selectedIds: ['a'] }), keydown(','))
    expect(styleActions.onFontSizeStep).not.toHaveBeenCalled()
  })

  it('resizes the selection while editing', () => {
    focusEditor()
    const ctx = makeCtx({ editing: { sourceId: 'a' } })
    handleGlobalKeydown(ctx, keydown(']'))
    expect(styleActions.onFontSizeStep).toHaveBeenCalledWith(ctx, { dir: 1, mode: 'point' })
  })

  it.each([
    ['b', 'bold'],
    ['i', 'italic'],
    ['u', 'underline'],
  ] as const)('toggles %s on selected shapes with Command+%s', (key, kind) => {
    const ctx = makeCtx({ selectedIds: ['a'] })
    const e = keydown(key)
    handleGlobalKeydown(ctx, e)
    expect(e.defaultPrevented).toBe(true)
    expect(styleActions.onTextToggle).toHaveBeenCalledWith(ctx, kind)
  })

  it('leaves Command+B/I/U to the browser while editing', () => {
    focusEditor()
    const e = keydown('b')
    handleGlobalKeydown(makeCtx({ editing: { sourceId: 'a' } }), e)
    expect(e.defaultPrevented).toBe(false)
    expect(styleActions.onTextToggle).not.toHaveBeenCalled()
  })

  it('stays out of ordinary inputs, even with shapes selected', () => {
    const input = document.createElement('input')
    document.body.appendChild(input)
    input.focus()
    const ctx = makeCtx({ selectedIds: ['a'] })
    for (const e of [keydown('l'), keydown(']'), keydown('>', { shiftKey: true }), keydown('b')]) {
      handleGlobalKeydown(ctx, e)
      expect(e.defaultPrevented).toBe(false)
    }
    noFormatCalls()
  })

  it('does nothing while editing with focus in a keep-edit ribbon field', () => {
    const input = document.createElement('input')
    document.body.appendChild(input)
    input.focus()
    const e = keydown('e')
    handleGlobalKeydown(makeCtx({ editing: { sourceId: 'a' }, selectedIds: ['a'] }), e)
    expect(e.defaultPrevented).toBe(false)
    noFormatCalls()
  })

  it('does nothing with nothing selected, with Shift, or with Alt', () => {
    handleGlobalKeydown(makeCtx(), keydown('l'))
    handleGlobalKeydown(makeCtx({ selectedIds: ['a'] }), keydown('L', { shiftKey: true }))
    handleGlobalKeydown(makeCtx({ selectedIds: ['a'] }), keydown('B', { shiftKey: true }))
    handleGlobalKeydown(makeCtx({ selectedIds: ['a'] }), keydown(']', { altKey: true }))
    noFormatCalls()
  })

  it('is a no-op in slide show, presenter, reading and master views', () => {
    for (const over of [
      { slideShow: { startAt: 0 } },
      { presenter: { startAt: 0 } },
      { viewMode: 'reading' },
      { masterItems: [] },
    ]) {
      for (const e of [
        keydown('l'),
        keydown(']'),
        keydown('>', { shiftKey: true }),
        keydown('b'),
      ]) {
        handleGlobalKeydown(makeCtx({ selectedIds: ['a'], ...over }), e)
        expect(e.defaultPrevented).toBe(false)
      }
    }
    noFormatCalls()
  })
})

describe('Enter / F2 on a selected text shape', () => {
  const nodes: Record<string, Record<string, unknown>> = {
    txt: { sourceId: 'txt', type: 'shape' },
    pic: { sourceId: 'pic', type: 'picture' },
    line: { sourceId: 'line', type: 'shape', line: {} },
  }
  const editCtx = (selectedIds: string[], over: Record<string, unknown> = {}) =>
    makeCtx({
      selectedIds,
      setEditing: vi.fn(),
      findNodeCtx: (id: string) => (nodes[id] ? { node: nodes[id], groupId: over.groupId } : null),
      ...over,
    })
  const key = (k: string, init: KeyboardEventInit = {}) =>
    new KeyboardEvent('keydown', { key: k, cancelable: true, ...init })

  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
  })

  it('Enter enters editing with the whole text selected', () => {
    const ctx = editCtx(['txt'], { groupId: 'g1' })
    const e = key('Enter')
    handleGlobalKeydown(ctx, e)
    expect(e.defaultPrevented).toBe(true)
    expect(ctx.setEditing).toHaveBeenCalledWith({ sourceId: 'txt', selectAll: true, groupId: 'g1' })
  })

  it('F2 enters editing with the caret after the text', () => {
    const ctx = editCtx(['txt'])
    const e = key('F2')
    handleGlobalKeydown(ctx, e)
    expect(e.defaultPrevented).toBe(true)
    expect(ctx.setEditing).toHaveBeenCalledWith({ sourceId: 'txt' })
  })

  it('a printable key still replaces the whole text', () => {
    const ctx = editCtx(['txt'])
    handleGlobalKeydown(ctx, key('a'))
    expect(ctx.setEditing).toHaveBeenCalledWith({ sourceId: 'txt', replaceWith: 'a' })
  })

  it('does nothing on a picture or a connector', () => {
    for (const id of ['pic', 'line']) {
      const ctx = editCtx([id])
      const e = key('Enter')
      handleGlobalKeydown(ctx, e)
      handleGlobalKeydown(ctx, key('F2'))
      expect(e.defaultPrevented).toBe(false)
      expect(ctx.setEditing).not.toHaveBeenCalled()
    }
  })

  it('ignores Shift+Enter, Alt+Enter and an already consumed Enter', () => {
    const ctx = editCtx(['txt'])
    handleGlobalKeydown(ctx, key('Enter', { shiftKey: true }))
    handleGlobalKeydown(ctx, key('Enter', { altKey: true }))
    const consumed = key('Enter')
    consumed.preventDefault()
    handleGlobalKeydown(ctx, consumed)
    expect(ctx.setEditing).not.toHaveBeenCalled()
  })

  it('does nothing while editing, in a text field, with several shapes, or in master/reading view', () => {
    for (const over of [
      { editing: { sourceId: 'txt' } },
      { masterItems: [] },
      { viewMode: 'reading' },
    ]) {
      const ctx = editCtx(['txt'], over)
      handleGlobalKeydown(ctx, key('Enter'))
      handleGlobalKeydown(ctx, key('F2'))
      expect(ctx.setEditing).not.toHaveBeenCalled()
    }
    const multi = editCtx(['txt', 'pic'])
    handleGlobalKeydown(multi, key('Enter'))
    expect(multi.setEditing).not.toHaveBeenCalled()

    const input = document.createElement('input')
    document.body.appendChild(input)
    input.focus()
    const field = editCtx(['txt'])
    handleGlobalKeydown(field, key('Enter'))
    handleGlobalKeydown(field, key('F2'))
    expect(field.setEditing).not.toHaveBeenCalled()
  })
})

describe('Paste Special and the Animation Painter', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
    window.getSelection()?.removeAllRanges()
  })

  it('⌘V pastes; ⌃⌘V is left for the menu to open Paste Special', () => {
    const paste = keydown('v')
    handleGlobalKeydown(makeCtx(), paste)
    expect(paste.defaultPrevented).toBe(true)
    expect(clipboardActions.pasteClipboard).toHaveBeenCalledTimes(1)

    const special = keydown('v', { ctrlKey: true })
    handleGlobalKeydown(makeCtx(), special)
    expect(special.defaultPrevented).toBe(false)
    expect(clipboardActions.pasteClipboard).toHaveBeenCalledTimes(1)
  })

  it('Escape puts the Animation Painter down before it deselects', () => {
    const setAnimPainter = vi.fn()
    const setSelectedIds = vi.fn()
    const ctx = makeCtx({
      animPainter: [{ sourceId: 'a' }],
      setAnimPainter,
      setSelectedIds,
      setStatus: vi.fn(),
      selectedIds: ['a'],
    })
    const esc = keydown('Escape', { metaKey: false })
    handleGlobalKeydown(ctx, esc)
    expect(setAnimPainter).toHaveBeenCalledWith(null)
    expect(setSelectedIds).not.toHaveBeenCalled()
    expect(esc.defaultPrevented).toBe(true)
  })
})

describe('a pick inside a chart', () => {
  it('Escape steps from the point to its series, then to the chart, then deselects', () => {
    const setChartPick = vi.fn()
    const setSelectedIds = vi.fn()
    const press = (chartPick: object | null) => {
      const esc = keydown('Escape', { metaKey: false })
      handleGlobalKeydown(
        makeCtx({ selectedIds: ['c'], chartPick, setChartPick, setSelectedIds }),
        esc,
      )
      expect(esc.defaultPrevented).toBe(true)
    }
    press({ sourceId: 'c', row: 1, pt: 2 })
    expect(setChartPick).toHaveBeenLastCalledWith({ sourceId: 'c', row: 1 })
    press({ sourceId: 'c', row: 1 })
    expect(setChartPick).toHaveBeenLastCalledWith(null)
    expect(setSelectedIds).not.toHaveBeenCalled()
    press(null)
    expect(setChartPick).toHaveBeenCalledTimes(2)
    expect(setSelectedIds).toHaveBeenCalledWith([])
  })
})

describe('cells picked in a table', () => {
  const cells = [0, 1].flatMap((row) => [0, 1].map((col) => ({ row, col })))
  const ref = { row: 0, col: 0 }
  const pickCtx = () =>
    makeCtx({
      selectedIds: ['tbl'],
      slide: { nodes: [{ type: 'table', sourceId: 'tbl', cells }] },
      tableRange: { sourceId: 'tbl', anchor: ref, focus: ref },
      setTableRange: vi.fn(),
      setSelectedIds: vi.fn(),
    })
  const plain = (key: string) => new KeyboardEvent('keydown', { key, cancelable: true })

  beforeEach(() => {
    document.body.innerHTML = ''
    ;(document.activeElement as HTMLElement | null)?.blur?.()
  })

  it('Tab, an arrow and Esc move or drop the pick while the focus is on the canvas', () => {
    const ctx = pickCtx()
    for (const key of ['Tab', 'ArrowRight', 'Escape']) {
      const e = plain(key)
      handleGlobalKeydown(ctx, e)
      expect(e.defaultPrevented).toBe(true)
    }
    // Tab goes through the table action, which adds a row past the last cell
    expect(tableActions.tabPick).toHaveBeenCalledWith(ctx, 1)
    expect(ctx.setTableRange).toHaveBeenCalledTimes(2)
    expect(ctx.setTableRange).toHaveBeenLastCalledWith(null)
  })

  it('leaves the same keys to a ribbon control that has the focus', () => {
    const button = document.createElement('button')
    document.body.append(button)
    button.focus()
    const ctx = pickCtx()
    const tab = plain('Tab')
    handleGlobalKeydown(ctx, tab)
    expect(tab.defaultPrevented).toBe(false)
    const enter = plain('Enter')
    handleGlobalKeydown(ctx, enter)
    expect(enter.defaultPrevented).toBe(false)
    // an arrow there is what it is for any selected object, not a move of the pick
    handleGlobalKeydown(ctx, plain('ArrowRight'))
    expect(ctx.setTableRange).not.toHaveBeenCalled()
  })

  it('a typed character opens the anchor cell and replaces its text', () => {
    const ctx = makeCtx({
      selectedIds: ['tbl'],
      slide: { nodes: [{ type: 'table', sourceId: 'tbl', cells }] },
      tableRange: { sourceId: 'tbl', anchor: { row: 1, col: 0 }, focus: { row: 1, col: 1 } },
      setEditing: vi.fn(),
      setEditingCell: vi.fn(),
    })
    const e = plain('x')
    handleGlobalKeydown(ctx, e)
    expect(e.defaultPrevented).toBe(true)
    expect(ctx.setEditingCell).toHaveBeenCalledWith({
      sourceId: 'tbl',
      row: 1,
      col: 0,
      replaceWith: 'x',
    })
  })

  it('a typed character with the focus on a ribbon control does not open a cell', () => {
    const button = document.createElement('button')
    document.body.append(button)
    button.focus()
    const ctx = makeCtx({
      selectedIds: ['tbl'],
      slide: { nodes: [{ type: 'table', sourceId: 'tbl', cells }] },
      tableRange: { sourceId: 'tbl', anchor: ref, focus: ref },
      setEditingCell: vi.fn(),
    })
    handleGlobalKeydown(ctx, plain('x'))
    expect(ctx.setEditingCell).not.toHaveBeenCalled()
  })

  it('Delete empties the picked cells, and never the table, whichever control has the focus', () => {
    const button = document.createElement('button')
    document.body.append(button)
    button.focus()
    const ctx = pickCtx()
    for (const key of ['Delete', 'Backspace']) {
      const e = plain(key)
      handleGlobalKeydown(ctx, e)
      expect(e.defaultPrevented).toBe(true)
    }
    expect(tableActions.clearTarget).toHaveBeenCalledTimes(2)
    expect(clipboardActions.deleteSelected).not.toHaveBeenCalled()
    handleGlobalKeydown(ctx, plain('Escape'))
    expect(ctx.setTableRange).toHaveBeenLastCalledWith(null)
    expect(ctx.setSelectedIds).not.toHaveBeenCalled()
  })
})

describe('Tab cycle and Option+arrow rotation', () => {
  const key = (k: string, init: KeyboardEventInit = {}) =>
    new KeyboardEvent('keydown', { key: k, cancelable: true, ...init })
  const box = { x: 10, y: 20, w: 100, h: 50, rotationDeg: 350 }
  const nodes = [
    { sourceId: 'bg', type: 'picture', background: true, box },
    { sourceId: 'a', type: 'shape', box },
    { sourceId: 'deco', type: 'shape', decoration: true, box },
    {
      sourceId: 'g',
      type: 'group',
      box,
      children: [
        { sourceId: 'g1', type: 'shape', box },
        { sourceId: 'g2', type: 'shape', box },
      ],
    },
    { sourceId: 'line', type: 'shape', line: {}, box },
  ]
  const ctxFor = (selectedIds: string[], over: Record<string, unknown> = {}) =>
    makeCtx({
      selectedIds,
      slide: { nodes },
      setSelectedIds: vi.fn(),
      onTransform: vi.fn(async () => {}),
      findNodeCtx: (id: string) => {
        const top = nodes.find((n) => n.sourceId === id)
        if (top) return { node: top }
        const child = nodes[3]!.children!.find((n) => n.sourceId === id)
        return child ? { node: child, groupId: 'g' } : null
      },
      ...over,
    })

  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
  })

  /** one Tab press from a selection: what is selected next, and the group it is inside */
  const press = (sel: string | null, entered: string | null, shiftKey = false) => {
    const ctx = ctxFor(sel ? [sel] : [], {
      enteredGroupId: entered,
      setEnteredGroupId: vi.fn(),
      groupIdOf: (id: string) => (entered && ['g1', 'g2'].includes(id) ? entered : undefined),
    })
    handleGlobalKeydown(ctx, key('Tab', { shiftKey }))
    const group = vi.mocked(ctx.setEnteredGroupId).mock.calls[0]
    return {
      id: (vi.mocked(ctx.setSelectedIds).mock.calls[0]![0] as string[])[0]!,
      entered: group ? (group[0] as string | null) : entered,
    }
  }

  it('Tab walks the objects back to front, goes into a group after selecting it, and wraps', () => {
    const order: string[] = []
    let at: { id: string | null; entered: string | null } = { id: null, entered: null }
    for (let i = 0; i < 6; i++) {
      at = press(at.id, at.entered)
      order.push(`${at.id}${at.entered ? ` in ${at.entered}` : ''}`)
    }
    // the group, its two members, then out to the next object
    expect(order).toEqual(['a', 'g', 'g1 in g', 'g2 in g', 'line', 'a'])
  })

  it('Shift+Tab walks back: from the first member to the group, from the next object to the last member', () => {
    expect(press('g2', 'g', true)).toEqual({ id: 'g1', entered: 'g' })
    expect(press('g1', 'g', true)).toEqual({ id: 'g', entered: null })
    expect(press('g', null, true)).toEqual({ id: 'a', entered: null })
    expect(press('a', null, true)).toEqual({ id: 'line', entered: null })
    expect(press('line', null, true)).toEqual({ id: 'g2', entered: 'g' })
  })

  it('Option+Right and Option+Left turn the shape 15 degrees', () => {
    const right = ctxFor(['a'])
    const e = key('ArrowRight', { altKey: true })
    handleGlobalKeydown(right, e)
    expect(e.defaultPrevented).toBe(true)
    expect(right.onTransform).toHaveBeenCalledWith(
      'a',
      { x: 10, y: 20, w: 100, h: 50, rotationDeg: 5 },
      undefined,
      undefined,
    )
    const left = ctxFor(['a'])
    handleGlobalKeydown(left, key('ArrowLeft', { altKey: true }))
    expect(vi.mocked(left.onTransform).mock.calls[0]![1]).toMatchObject({ rotationDeg: 335 })
  })

  it('Option+Up, a connector and the master view are left alone', () => {
    const up = ctxFor(['a'])
    const e = key('ArrowUp', { altKey: true })
    handleGlobalKeydown(up, e)
    expect(e.defaultPrevented).toBe(false)
    const line = ctxFor(['line'])
    handleGlobalKeydown(line, key('ArrowRight', { altKey: true }))
    const master = ctxFor(['a'], { masterItems: [] })
    handleGlobalKeydown(master, key('ArrowRight', { altKey: true }))
    const table = ctxFor(['t'], {
      findNodeCtx: () => ({ node: { sourceId: 't', type: 'table', box } }),
    })
    handleGlobalKeydown(table, key('ArrowRight', { altKey: true }))
    for (const c of [up, line, master, table]) expect(c.onTransform).not.toHaveBeenCalled()
  })
})

describe('non-Latin keyboard layouts (#3520)', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    document.body.innerHTML = ''
  })

  it('resolves Ctrl+C / Ctrl+V by physical key under an Arabic layout', () => {
    const ctx = makeCtx({ selectedIds: ['s1'] })
    // Arabic keyboard: the KeyC position emits 'ؤ', KeyV emits 'ر', but e.code stays Latin.
    const copy = new KeyboardEvent('keydown', {
      key: 'ؤ',
      code: 'KeyC',
      ctrlKey: true,
      cancelable: true,
    })
    handleGlobalKeydown(ctx, copy, 'Win32')
    expect(copy.defaultPrevented).toBe(true)
    expect(clipboardActions.copySelected).toHaveBeenCalledTimes(1)

    const paste = new KeyboardEvent('keydown', {
      key: 'ر',
      code: 'KeyV',
      ctrlKey: true,
      cancelable: true,
    })
    handleGlobalKeydown(ctx, paste, 'Win32')
    expect(paste.defaultPrevented).toBe(true)
    expect(clipboardActions.pasteClipboard).toHaveBeenCalledTimes(1)
  })

  it('does not turn AltGraph letters into chords', () => {
    const e = new KeyboardEvent('keydown', {
      key: 'c',
      code: 'KeyC',
      ctrlKey: true,
      altKey: true,
      cancelable: true,
    })
    // getModifierState is not populated by the constructor in jsdom; emulate AltGraph
    vi.spyOn(e, 'getModifierState').mockReturnValue(true)
    handleGlobalKeydown(makeCtx({ selectedIds: ['s1'] }), e, 'Win32')
    expect(clipboardActions.copySelected).not.toHaveBeenCalled()
  })
})
