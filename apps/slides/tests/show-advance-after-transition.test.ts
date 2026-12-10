// A timed slide stays for its advance time after the transition into it has finished.
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement, useEffect } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import type { RenderSlide } from '@genoffice/pptx-render'

vi.mock('react-konva', () => {
  const stub = () => null
  return { Stage: stub, Layer: stub, Rect: stub, Group: stub, Image: stub, Path: stub }
})
vi.mock('../src/renderer/components/AnimatedSlide', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../src/renderer/components/AnimatedSlide')>()),
  AnimatedSlideStage: () => null,
}))
vi.mock('../src/renderer/SlideThumb', () => ({ SlideThumb: () => null }))
// jsdom has no 2D canvas: the transition is stood in for by a clock of its duration
vi.mock('../src/renderer/components/TransitionCanvas', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../src/renderer/components/TransitionCanvas')>()),
  TransitionCanvas: ({ play, onDone }: { play: { durationMs: number }; onDone: () => void }) => {
    useEffect(() => {
      const timer = setTimeout(onDone, play.durationMs)
      return () => clearTimeout(timer)
    }, [])
    return null
  },
}))

import { SlideShowView } from '../src/renderer/components/SlideShowView'
import {
  finishRehearse,
  rehearseAfterTransition,
  showAdvanceDelay,
  startRehearse,
  switchRehearsePage,
} from '../src/renderer/slideshow-utils'
import { buildTimeline, totalDurationMs } from '../src/renderer/video-export/timeline'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const resolved =
  <T>(v: T) =>
  () =>
    Promise.resolve(v)

function stubApi(transitionMs: number | null) {
  ;(window as unknown as { slidesApi: unknown }).slidesApi = {
    getTransition: (i: number) =>
      Promise.resolve(i === 1 && transitionMs != null ? 'vortex' : 'none'),
    getShowTiming: (i: number) =>
      Promise.resolve({
        advanceMs: i === 1 ? 1200 : null,
        narrationIds: [],
        ...(i === 1 && transitionMs != null
          ? { transition: { variant: null, durationMs: transitionMs } }
          : {}),
      }),
    getAnimations: resolved([]),
    getShapeKeys: resolved([]),
    getSlideLinks: resolved([]),
    getSlideActions: resolved([]),
    getRunLinks: resolved([]),
    getMediaData: resolved(null),
    setShowFullScreen: resolved(undefined),
  }
}

const slides = [0, 1, 2].map(
  () => ({ widthPx: 960, heightPx: 540, nodes: [], hidden: false }) as unknown as RenderSlide,
)

const roots: Array<{ root: Root; container: HTMLElement }> = []
afterEach(() => {
  vi.useRealTimers()
  for (const { root, container } of roots.splice(0)) {
    act(() => root.unmount())
    container.remove()
  }
})

async function showOnSlide2(transitionMs: number | null) {
  stubApi(transitionMs)
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  await act(async () => {
    root.render(
      createElement(SlideShowView, { slides, images: new Map(), startAt: 0, onExit: vi.fn() }),
    )
  })
  await act(async () => {
    await new Promise((r) => setTimeout(r, 50))
  })
  roots.push({ root, container })
  const show = container.querySelector('.slideshow') as HTMLElement
  const counter = () => show.querySelector('.ss-counter')?.textContent
  expect(counter()).toBe('1 / 3')
  vi.useFakeTimers()
  act(() => {
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true }))
  })
  expect(counter()).toBe('2 / 3')
  const pass = (ms: number) => act(() => void vi.advanceTimersByTime(ms))
  return { counter, pass }
}

describe('timed advance and the transition into the slide', () => {
  it('a 4 s transition plays out, then the slide stays its 1.2 s', async () => {
    const { counter, pass } = await showOnSlide2(4000)
    pass(1300)
    expect(counter()).toBe('2 / 3')
    pass(2700)
    pass(1190)
    expect(counter()).toBe('2 / 3')
    pass(20)
    expect(counter()).toBe('3 / 3')
  })

  it('without a transition the slide stays its 1.2 s from the page turn', async () => {
    const { counter, pass } = await showOnSlide2(null)
    pass(1190)
    expect(counter()).toBe('2 / 3')
    pass(20)
    expect(counter()).toBe('3 / 3')
  })

  it('no wait is set while the transition runs', () => {
    expect(showAdvanceDelay(1200, true)).toBeNull()
    expect(showAdvanceDelay(1200, false)).toBe(1200)
    expect(showAdvanceDelay(null, false)).toBeNull()
  })
})

describe('rehearsed time of a slide entered through a transition', () => {
  it('is counted from the end of the transition, so the timed show plays the slide as long as it was rehearsed', () => {
    let timing = startRehearse(2, 0, 0)
    timing = switchRehearsePage(timing, 1, 2000, true)
    timing = rehearseAfterTransition(timing, 6000)
    expect(finishRehearse(timing, 9000)).toEqual([2, 3])
  })

  it('a slide left while its transition still plays is visited with none of the transition counted', () => {
    let timing = startRehearse(3, 0, 0)
    timing = switchRehearsePage(timing, 1, 2000, true)
    timing = switchRehearsePage(timing, 2, 3500, true)
    timing = rehearseAfterTransition(timing, 5000)
    expect(timing.perPageMs[1]).toBe(1)
    expect(finishRehearse(timing, 9000)).toEqual([2, 1, 4])
  })

  it('a transition replayed into the slide already showing is left out of its time', () => {
    let timing = startRehearse(1, 0, 0)
    timing = switchRehearsePage(timing, timing.currentIndex, 2000, true)
    timing = rehearseAfterTransition(timing, 6000)
    expect(finishRehearse(timing, 9000)).toEqual([5])
  })

  it('a transition that ends with none pending keeps the time already on the slide', () => {
    const timing = switchRehearsePage(startRehearse(2, 0, 0), 1, 2000)
    expect(rehearseAfterTransition(timing, 6000)).toBe(timing)
    expect(finishRehearse(timing, 9000)).toEqual([2, 7])
  })
})

describe('exported movie of a timed deck', () => {
  it('lasts the transitions plus every slide time: 64.8 s for 19 transitions and 20 slides of 1.2 s', () => {
    const transitionsMs = [
      1250, 1250, 1250, 1250, 1250, 1250, 4000, 4000, 4000, 4000, 3250, 3250, 1300, 2000, 1600,
      2000, 1500, 1600, 800,
    ]
    const deck = [null, ...transitionsMs].map((durationMs, index) => ({
      index,
      transition: durationMs == null ? ('none' as const) : ('vortex' as const),
      transitionOptions: { variant: null, durationMs },
      advanceMs: 1200,
      narrationMs: 0,
      steps: [],
    }))
    const total = totalDurationMs(buildTimeline(deck, { defaultSlideMs: 5000, useTimings: true }))
    expect(total).toBe(64_800)
  })
})
