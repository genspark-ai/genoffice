import { afterEach, describe, expect, it, vi } from 'vitest'
import type { ActionCtx, SlideShowState } from '../src/renderer/action-context'
import type { ShowSetup } from '../src/shared/ipc'
import {
  playCustomShow,
  startPresenterView,
  startRecordShow,
  startRehearseShow,
  startSlideShow,
  switchPresenterToShow,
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
})
