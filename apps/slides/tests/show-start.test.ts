import { afterEach, describe, expect, it, vi } from 'vitest'
import type { ActionCtx, SlideShowState } from '../src/renderer/action-context'
import type { ShowSetup } from '../src/shared/ipc'
import {
  exitSlideShow,
  playCustomShow,
  startPresenterView,
  startRecordShow,
  startRehearseShow,
  startSlideShow,
  switchPresenterToShow,
  switchShowToPresenter,
} from '../src/renderer/show-actions'

const setup: ShowSetup = {
  loop: true,
  showNarration: true,
  showAnimation: true,
  useTimings: false,
  range: { start: 2, end: 3 },
  customShow: null,
  type: 'speaker',
}

/** a context whose show state behaves like React's: a value, or a function of the state before */
function ctxWith(over: Partial<ActionCtx> = {}) {
  let show: SlideShowState | null = over.slideShow ?? null
  const setSlideShow = vi.fn(
    (next: SlideShowState | null | ((now: SlideShowState | null) => SlideShowState | null)) => {
      show = typeof next === 'function' ? next(show) : next
    },
  )
  const ctx = {
    slides: [{}, {}, {}, {}],
    current: 0,
    slideShow: null,
    presenter: null,
    showSetup: setup,
    showSetupLoadRef: { current: null },
    customShows: [],
    setEditing: vi.fn(),
    setCtxMenu: vi.fn(),
    setCustomShowDlgOpen: vi.fn(),
    setStatus: vi.fn(),
    ...over,
    setSlideShow,
  } as unknown as ActionCtx
  return { ctx, setSlideShow, show: () => show }
}

const settle = () => new Promise((resolve) => setTimeout(resolve, 0))

describe('starting a show', () => {
  afterEach(() => document.body.classList.remove('show-curtain'))

  it('is in the show by the time the call returns, on the setup the app already holds', () => {
    const { ctx, show } = ctxWith()
    startSlideShow(ctx, true)
    expect(show()).toEqual({ startAt: 1, customOrder: [1, 2], setup })
  })

  it('starts a custom show the same way, with the setup but its own slides', () => {
    const { ctx, show } = ctxWith()
    playCustomShow(ctx, { id: 'a', name: 'A', slideIndices: [3, 0] })
    expect(show()).toEqual({ startAt: 3, customOrder: [3, 0], setup })
  })

  it('does nothing while a show or the presenter view is already on', () => {
    const { ctx, setSlideShow } = ctxWith({ slideShow: { startAt: 0 } })
    startSlideShow(ctx, true)
    playCustomShow(ctx, { id: 'a', name: 'A', slideIndices: [1] })
    expect(setSlideShow).not.toHaveBeenCalled()
  })
})

describe('starting a show right after a deck opened', () => {
  afterEach(() => document.body.classList.remove('show-curtain'))

  it("uses the new deck's setup once the app holds it, nothing of the deck before", () => {
    const other: ShowSetup = { ...setup, loop: false, range: null }
    const { ctx, show } = ctxWith({ showSetup: other })
    startSlideShow(ctx, true)
    expect(show()).toEqual({ startAt: 0, setup: other })
  })

  it('waits for the setup still being read, then starts on it', async () => {
    let arrive!: (s: ShowSetup | null) => void
    const load = new Promise<ShowSetup | null>((resolve) => (arrive = resolve))
    const { ctx, show } = ctxWith({ showSetup: null, showSetupLoadRef: { current: load } })
    startSlideShow(ctx, true)
    expect(show()).toBeNull()
    arrive(setup)
    await settle()
    expect(show()).toEqual({ startAt: 1, customOrder: [1, 2], setup })
  })

  it('ignores a second start during the wait', async () => {
    let arrive!: (s: ShowSetup | null) => void
    const load = new Promise<ShowSetup | null>((resolve) => (arrive = resolve))
    const { ctx, show, setSlideShow } = ctxWith({
      showSetup: null,
      showSetupLoadRef: { current: load },
    })
    startSlideShow(ctx, true)
    startSlideShow(ctx, false)
    playCustomShow(ctx, { id: 'a', name: 'A', slideIndices: [3] })
    arrive(setup)
    await settle()
    expect(setSlideShow).toHaveBeenCalledTimes(1)
    expect(show()).toEqual({ startAt: 1, customOrder: [1, 2], setup })
  })

  it('gives up, curtain lifted, when another deck was opened during the wait', async () => {
    let arrive!: (s: ShowSetup | null) => void
    const load = new Promise<ShowSetup | null>((resolve) => (arrive = resolve))
    const ref = { current: load }
    const { ctx, setSlideShow } = ctxWith({ showSetup: null, showSetupLoadRef: ref })
    startSlideShow(ctx, true)
    expect(document.body.classList.contains('show-curtain')).toBe(true)
    ref.current = Promise.resolve(null)
    arrive(setup)
    await settle()
    expect(setSlideShow).not.toHaveBeenCalled()
    expect(document.body.classList.contains('show-curtain')).toBe(false)
  })

  it('leaves a show that started meanwhile as it is', async () => {
    let arrive!: (s: ShowSetup | null) => void
    const load = new Promise<ShowSetup | null>((resolve) => (arrive = resolve))
    const { ctx, show, setSlideShow } = ctxWith({
      showSetup: null,
      showSetupLoadRef: { current: load },
    })
    startSlideShow(ctx, true)
    setSlideShow({ startAt: 2, rehearse: true })
    arrive(setup)
    await settle()
    expect(show()).toEqual({ startAt: 2, rehearse: true })
  })

  it('plays everything once for a deck whose setup could not be read', async () => {
    const { ctx, show } = ctxWith({ showSetup: null })
    startSlideShow(ctx, true)
    await settle()
    expect(show()).toEqual({ startAt: 0 })
  })

  it('plays the custom show Set Up Show names, from its first slide or from the current one', () => {
    const named = { ...setup, range: null, customShow: 4 }
    const customShows = [{ id: '4', name: 'Short', slideIndices: [3, 1, 9] }]
    const fromStart = ctxWith({ showSetup: named, customShows })
    startSlideShow(fromStart.ctx, true)
    expect(fromStart.show()).toMatchObject({ startAt: 3, customOrder: [3, 1] })

    const inside = ctxWith({ showSetup: named, customShows, current: 1 })
    startSlideShow(inside.ctx, false)
    expect(inside.show()).toMatchObject({ startAt: 1, customOrder: [3, 1] })

    const outside = ctxWith({ showSetup: named, customShows, current: 2 })
    startSlideShow(outside.ctx, false)
    expect(outside.show()).toMatchObject({ startAt: 2 })
    expect(outside.show()!.customOrder).toBeUndefined()

    // the show was removed since: the whole deck plays
    const gone = ctxWith({ showSetup: named, customShows: [] })
    startSlideShow(gone.ctx, true)
    expect(gone.show()!.customOrder).toBeUndefined()
  })
})

describe('the other ways into a show follow Set Up Show too', () => {
  afterEach(() => document.body.classList.remove('show-curtain'))

  it('a rehearsal and a recording play the range the setup names', () => {
    const rehearsal = ctxWith()
    startRehearseShow(rehearsal.ctx)
    expect(rehearsal.show()).toEqual({ startAt: 1, customOrder: [1, 2], setup, rehearse: true })

    const recording = ctxWith({ current: 2 })
    startRecordShow(recording.ctx, false)
    expect(recording.show()).toEqual({ startAt: 2, customOrder: [1, 2], setup, record: true })
  })

  it('the presenter view plays the custom show the setup names, and hands it on to the full-screen show', () => {
    const named = { ...setup, range: null, customShow: 4 }
    const setPresenter = vi.fn()
    const { ctx, show } = ctxWith({
      showSetup: named,
      customShows: [{ id: '4', name: 'Picked', slideIndices: [3, 0] }],
      setPresenter,
      setCurrent: vi.fn(),
    })
    startPresenterView(ctx, true)
    expect(setPresenter).toHaveBeenCalledWith({ startAt: 3, customOrder: [3, 0], setup: named })
    expect(show()).toBeNull()

    switchPresenterToShow({ ...ctx, presenter: setPresenter.mock.calls[0]![0] }, 0)
    expect(show()).toEqual({ startAt: 0, customOrder: [3, 0], setup: named })
  })

  it('Use Slide Show inside a custom show a link led to goes on in that custom show', () => {
    const { ctx, show } = ctxWith({ setPresenter: vi.fn(), setCurrent: vi.fn() })
    const sequence = {
      seq: { startAt: 3, customOrder: [3, 1] },
      frames: [{ seq: { startAt: 0 }, pos: 0, slide: 0, visited: [], back: true }],
      revealed: [2],
    }
    switchPresenterToShow({ ...ctx, presenter: { startAt: 0 } }, 1, sequence)
    expect(show()).toEqual({ startAt: 1, sequence })
    switchPresenterToShow({ ...ctx, presenter: { startAt: 0 } }, 1)
    expect(show()).toEqual({ startAt: 1 })
    // the order the show began with is kept under the linked show: its end comes back to it
    switchPresenterToShow({ ...ctx, presenter: { startAt: 0, customOrder: [0, 2] } }, 1, sequence)
    expect(show()).toEqual({ startAt: 1, customOrder: [0, 2], sequence })
    const setPresenter = vi.fn()
    switchShowToPresenter(
      { ...ctx, setPresenter, slideShow: { startAt: 0, customOrder: [0, 2] } },
      1,
      undefined,
      undefined,
      sequence,
    )
    expect(setPresenter).toHaveBeenCalledWith({ startAt: 1, customOrder: [0, 2], sequence })
    switchPresenterToShow({ ...ctx, presenter: { startAt: 0, customOrder: [0, 2] } }, 1)
    expect(show()).toEqual({ startAt: 1 })
  })
})

describe('a show started over an open text edit', () => {
  afterEach(() => {
    document.body.classList.remove('show-curtain')
    document.body.innerHTML = ''
  })

  /** a focused text editor whose blur commits a tick later, as the overlay's does */
  function typing(over: Partial<ActionCtx> = {}) {
    const made = ctxWith({
      editing: { sourceId: 'a' },
      editingActiveRef: { current: true },
      ...over,
    } as Partial<ActionCtx>)
    const { ctx } = made
    const committed = { ...ctx, editing: null, slides: [{ typed: true }, {}, {}, {}] }
    Object.assign(ctx, { latest: () => (ctx.editingActiveRef.current ? ctx : committed) })
    const editor = document.createElement('div')
    editor.tabIndex = 0
    // jsdom does not implement isContentEditable
    Object.defineProperty(editor, 'isContentEditable', { value: true })
    editor.addEventListener('blur', () => {
      setTimeout(() => {
        ctx.editingActiveRef.current = false
      }, 10)
    })
    document.body.append(editor)
    editor.focus()
    return made
  }

  it('waits for the typed text to be committed, then starts once from the slide it was asked for', async () => {
    const { ctx, show, setSlideShow } = typing({ current: 2 })
    startSlideShow(ctx, false)
    // a second start while the first waits (the key and its menu item both fire)
    startSlideShow(ctx, false)
    expect(show()).toBeNull()
    expect(ctx.editingActiveRef.current).toBe(true)

    await new Promise((resolve) => setTimeout(resolve, 150))
    expect(setSlideShow).toHaveBeenCalledTimes(1)
    expect(show()).toEqual({ startAt: 2, customOrder: [1, 2], setup })
  })

  it('is back in that text edit when the show ends on its slide, and not when it ends elsewhere', async () => {
    for (const [endsOn, reopened] of [
      [2, true],
      [3, false],
    ] as const) {
      const startEdit = vi.fn()
      const { ctx } = typing({ current: 2 })
      startSlideShow(ctx, false)
      await new Promise((resolve) => setTimeout(resolve, 150))
      const after = {
        ...ctx,
        editing: null,
        slideShow: null,
        current: endsOn,
        findNodeCtx: () => ({}),
        startEdit,
      }
      Object.assign(ctx, { latest: () => after, setCurrent: vi.fn() })
      exitSlideShow(ctx, endsOn)
      await new Promise((resolve) => setTimeout(resolve, 20))
      expect(startEdit.mock.calls).toEqual(reopened ? [['a']] : [])
    }
  })

  it('is back in the table cell it was started from, when that cell is still there', async () => {
    for (const [cells, reopened] of [
      [[{ row: 1, col: 2 }], true],
      [[{ row: 0, col: 0 }], false],
    ] as const) {
      const setEditingCell = vi.fn()
      const startEdit = vi.fn()
      const { ctx } = typing({
        editing: null,
        editingCell: { sourceId: 't', row: 1, col: 2 },
      } as Partial<ActionCtx>)
      startSlideShow(ctx, false)
      await new Promise((resolve) => setTimeout(resolve, 150))
      const after = {
        ...ctx,
        editingCell: null,
        slideShow: null,
        findNodeCtx: () => ({ node: { type: 'table', cells } }),
        startEdit,
        setEditingCell,
      }
      Object.assign(ctx, { latest: () => after, setCurrent: vi.fn() })
      exitSlideShow(ctx, 0)
      await new Promise((resolve) => setTimeout(resolve, 20))
      expect(setEditingCell.mock.calls).toEqual(
        reopened ? [[{ sourceId: 't', row: 1, col: 2 }]] : [],
      )
      expect(startEdit).not.toHaveBeenCalled()
    }
  })

  it('is back in the SmartArt item it was started from, with what was picked in its text', async () => {
    const item = (): HTMLTextAreaElement => {
      const el = document.createElement('textarea')
      el.className = 'smartart-inline-edit'
      el.dataset.smartartInline = '1.0'
      el.dataset.smartartSource = 'dgm'
      el.value = 'Make it'
      document.body.append(el)
      return el
    }
    const typed = item()
    typed.focus()
    typed.setSelectionRange(2, 4)
    // its blur keeps the text and takes the editor away
    typed.addEventListener('blur', () => typed.remove())
    const { ctx, show } = ctxWith({ editingActiveRef: { current: false } } as Partial<ActionCtx>)
    Object.assign(ctx, { latest: () => ctx })
    startSlideShow(ctx, false)
    await new Promise((resolve) => setTimeout(resolve, 20))
    expect(show()).toMatchObject({ startAt: 0 })
    expect(document.querySelector('.smartart-inline-edit')).toBeNull()

    let reopened: HTMLTextAreaElement | undefined
    const openSmartArtText = vi.fn(() => {
      reopened = item()
      // the editor opens with all its text picked
      reopened.select()
    })
    const startEdit = vi.fn()
    const after = { ...ctx, slideShow: null, findNodeCtx: () => ({}), startEdit, openSmartArtText }
    Object.assign(ctx, { latest: () => after, setCurrent: vi.fn() })
    exitSlideShow(ctx, 0)
    await new Promise((resolve) => setTimeout(resolve, 50))
    expect(openSmartArtText.mock.calls).toEqual([['dgm', [1, 0]]])
    expect(startEdit).not.toHaveBeenCalled()
    expect(document.activeElement).toBe(reopened)
    expect([reopened!.selectionStart, reopened!.selectionEnd]).toEqual([2, 4])
  })

  it('a show started with no text edit open ends with none', async () => {
    const startEdit = vi.fn()
    const { ctx } = ctxWith()
    startSlideShow(ctx, false)
    Object.assign(ctx, {
      latest: () => ({ ...ctx, findNodeCtx: () => ({}), startEdit }),
      setCurrent: vi.fn(),
    })
    exitSlideShow(ctx, 0)
    await settle()
    expect(startEdit).not.toHaveBeenCalled()
  })

  it('does not start when another show began while it waited', async () => {
    const { ctx, show } = typing()
    const running = { ...ctx, editing: null, presenter: { startAt: 0 } }
    Object.assign(ctx, { latest: () => running })
    startPresenterView(ctx, true)
    await new Promise((resolve) => setTimeout(resolve, 150))
    expect(show()).toBeNull()
    // and the end of that other show does not reopen the edit
    const startEdit = vi.fn()
    const after = { ...ctx, editing: null, presenter: null, findNodeCtx: () => ({}), startEdit }
    Object.assign(ctx, { latest: () => after, setCurrent: vi.fn() })
    exitSlideShow(ctx, 0)
    await new Promise((resolve) => setTimeout(resolve, 20))
    expect(startEdit).not.toHaveBeenCalled()
  })
})
