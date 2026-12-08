import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { StrictMode, act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { useLinkedShow } from '../src/renderer/linked-show'
import { heldInput, showHold, type ShowInput } from '../src/renderer/show-keys'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const loader = vi.hoisted(() => ({ fails: false }))
vi.mock('../src/renderer/image-loader', () => ({
  createImageLoader: () => {
    if (loader.fails) throw new Error('no pictures')
    return { load: () => {}, pending: () => 0, dispose: () => {} }
  },
}))

// the strokes' picture needs a canvas; what Keep sends is not under test here
vi.mock('../src/renderer/show-actions', () => ({
  showInkOp: () => ({ fitWidthPx: 960, slides: [] }),
}))

type Hook = ReturnType<typeof useLinkedShow>
const link = { kind: 'presentation' as const, target: 'other.pptx', slide: 2 }
const deck = { slides: [], startAt: 1, customShows: [] }

describe('a show following a link to another presentation', () => {
  let root: Root
  let hook: Hook
  let log: string[]
  /** lets the presentation come back from the main process */
  let hand: (value: typeof deck | null) => void
  const settle = () => act(() => new Promise<void>((resolve) => setTimeout(resolve, 20)))

  beforeEach(() => {
    log = []
    loader.fails = false
    window.slidesApi = {
      openLinkedDeck: vi.fn(() => {
        log.push('open')
        return new Promise((resolve) => (hand = resolve))
      }),
      activateLinkedDeck: vi.fn(async () => {
        log.push('activate')
        return true
      }),
      closeLinkedDeck: vi.fn(async (pendingOnly?: boolean) => {
        log.push(pendingOnly ? 'drop' : 'close')
      }),
    } as unknown as typeof window.slidesApi
    root = createRoot(document.body.appendChild(document.createElement('div')))
    const Probe = () => {
      hook = useLinkedShow()
      return null
    }
    act(() => root.render(createElement(Probe)))
  })
  afterEach(() => act(() => root.unmount()))

  it('holds the calling show from the link until the presentation is up, and only then has the show read from it', async () => {
    act(() => hook.open(link))
    expect(hook.busy).toBe(true)
    expect(hook.show).toBeNull()

    hand(deck)
    await settle()
    expect(log).toEqual(['open', 'activate'])
    expect(hook.show?.startAt).toBe(1)
    expect(hook.busy).toBe(false)

    act(() => hook.close())
    expect(hook.show).toBeNull()
    expect(log).toEqual(['open', 'activate', 'close'])
  })

  it('lets go of a presentation that could not be put up: the show carries on and another link opens', async () => {
    loader.fails = true
    act(() => hook.open(link))
    hand(deck)
    await settle()
    expect(log).toEqual(['open', 'drop'])
    expect(hook.show).toBeNull()
    expect(hook.busy).toBe(false)

    loader.fails = false
    act(() => hook.open(link))
    hand(deck)
    await settle()
    expect(log).toEqual(['open', 'drop', 'open', 'activate'])
    expect(hook.show).not.toBeNull()
  })

  it('a refused link releases the calling show', async () => {
    act(() => hook.open(link))
    hand(null)
    await settle()
    expect(hook.busy).toBe(false)
    expect(log).toEqual(['open', 'drop'])
  })

  it('a show that ends while the presentation is being switched to closes it again', async () => {
    let switched: (ok: boolean) => void = () => {}
    vi.mocked(window.slidesApi.activateLinkedDeck).mockImplementation(() => {
      log.push('activate')
      return new Promise((resolve) => (switched = resolve))
    })
    act(() => hook.open(link))
    hand(deck)
    await settle()
    expect(log).toEqual(['open', 'activate'])

    act(() => root.unmount())
    root = createRoot(document.body.appendChild(document.createElement('div')))
    switched(true)
    await settle()
    expect(log).toEqual(['open', 'activate', 'close'])
  })

  it('hands the presentation to another view without closing it, and that view closes it', async () => {
    act(() => hook.open(link))
    hand(deck)
    await settle()
    const taken: Array<Hook['show']> = []
    act(() => void taken.push(hook.handOver(0)))
    const handed = taken[0]!
    expect(handed.startAt).toBe(0)
    expect(hook.show).toBeNull()
    act(() => root.unmount())
    await settle()
    expect(log).toEqual(['open', 'activate'])

    root = createRoot(document.body.appendChild(document.createElement('div')))
    const Taker = () => {
      hook = useLinkedShow(handed)
      return null
    }
    act(() => root.render(createElement(StrictMode, null, createElement(Taker))))
    await settle()
    expect(hook.show?.startAt).toBe(0)
    expect(log).toEqual(['open', 'activate'])
    act(() => hook.close())
    expect(hook.show).toBeNull()
    expect(log).toEqual(['open', 'activate', 'close'])
  })
})

describe('ink kept in a linked presentation before it is handed to another view', () => {
  let root: Root
  let hook: Hook
  const settle = () => act(() => new Promise<void>((resolve) => setTimeout(resolve, 20)))
  const plain = { widthPx: 960, heightPx: 540, nodes: [] }
  const inked = { ...plain, nodes: [{ type: 'picture', ink: [] }] }
  let kept: 'kept' | 'discarded' | 'cancel'

  beforeEach(() => {
    loader.fails = false
    kept = 'kept'
    window.slidesApi = {
      openLinkedDeck: vi.fn(async () => ({
        slides: [plain],
        startAt: 0,
        customShows: [],
        canKeepInk: true,
      })),
      activateLinkedDeck: vi.fn(async () => true),
      closeLinkedDeck: vi.fn(async () => {}),
      keepLinkedDeckInk: vi.fn(async () => kept),
      getLinkedDeckSlides: vi.fn(async () => [inked]),
    } as unknown as typeof window.slidesApi
    root = createRoot(document.body.appendChild(document.createElement('div')))
    const Probe = () => {
      hook = useLinkedShow()
      return null
    }
    act(() => root.render(createElement(Probe)))
  })
  afterEach(() => act(() => root.unmount()))

  const keepAndHandOver = async () => {
    act(() => hook.open(link))
    await settle()
    let left = false
    await act(async () => {
      left = await hook.keepInk({})
    })
    const taken: Array<Hook['show']> = []
    const sequence = { seq: { startAt: 0, customOrder: [0] }, frames: [] }
    act(() => void taken.push(hook.handOver(0, sequence)))
    return { left, handed: taken[0]! }
  }

  it('the view it goes on in draws the slides with the ink, inside the custom show it was in', async () => {
    const { left, handed } = await keepAndHandOver()
    expect(left).toBe(true)
    expect(handed.slides).toEqual([inked])
    expect(handed.sequence).toEqual({ seq: { startAt: 0, customOrder: [0] }, frames: [] })
  })

  it('ink that was not written leaves the slides as they were', async () => {
    kept = 'discarded'
    const { left, handed } = await keepAndHandOver()
    expect(left).toBe(true)
    expect(handed.slides).toEqual([plain])
    expect(window.slidesApi.getLinkedDeckSlides).not.toHaveBeenCalled()
  })
})

describe('what reaches a show that is held', () => {
  const free = showHold({ asking: false, loading: false, linked: false })
  const loading = showHold({ asking: false, loading: true, linked: false })
  const linked = showHold({ asking: false, loading: false, linked: true })
  const question = showHold({ asking: true, loading: true, linked: true })
  const inputs: ShowInput[] = ['key', 'click', 'hover', 'menu', 'ink', 'timer', 'audience']

  it.each(inputs)('%s runs in a show nothing holds', (input) => {
    expect(free).toBeNull()
    expect(heldInput(free, input)).toBe('run')
  })

  it.each(inputs.filter((i) => i !== 'key'))(
    '%s is dropped while a linked presentation loads, plays, or the ink question is up',
    (input) => {
      for (const hold of [loading, linked, question]) expect(heldInput(hold, input)).toBe('drop')
    },
  )

  it('a key is taken while the linked presentation loads, so nothing under the show gets it', () => {
    expect(heldInput(loading, 'key')).toBe('consume')
  })

  it('a key is left to the ink question and to the linked show, which handle keys themselves', () => {
    expect(question).toBe('question')
    expect(heldInput(question, 'key')).toBe('drop')
    expect(heldInput(linked, 'key')).toBe('drop')
  })
})
