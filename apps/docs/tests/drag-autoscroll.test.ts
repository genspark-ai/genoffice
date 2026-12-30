import { afterEach, describe, expect, it, vi } from 'vitest'
import { dragAutoscroll, edgeDepth, edgeScrollStep } from '../src/renderer/editor/drag-autoscroll'

describe('edgeDepth', () => {
  it('is zero away from the edges', () => {
    expect(edgeDepth(300, 100, 700)).toBe(0)
    expect(edgeDepth(124, 100, 700)).toBe(0)
    expect(edgeDepth(676, 100, 700)).toBe(0)
  })

  it('grows toward the edge and stops at it for a pointer outside the pane', () => {
    expect(edgeDepth(690, 100, 700)).toBe(14)
    expect(edgeDepth(110, 100, 700)).toBe(-14)
    expect(edgeDepth(699, 100, 700)).toBe(23)
    expect(edgeDepth(900, 100, 700)).toBe(23)
    expect(edgeDepth(-50, 100, 700)).toBe(-23)
  })

  it('splits a pane shorter than two bands in the middle', () => {
    expect(edgeDepth(110, 100, 120)).toBe(0)
    expect(edgeDepth(118, 100, 120)).toBe(8)
    expect(edgeDepth(102, 100, 120)).toBe(-8)
  })
})

describe('edgeScrollStep', () => {
  it('scales with depth and elapsed time, in the direction of the edge', () => {
    expect(edgeScrollStep(23, 16)).toBe(12)
    expect(edgeScrollStep(-23, 16)).toBe(-12)
    expect(edgeScrollStep(23, 32)).toBe(23)
    expect(edgeScrollStep(4, 16)).toBe(2)
    expect(edgeScrollStep(1, 1)).toBe(1)
  })
})

describe('dragAutoscroll', () => {
  afterEach(() => vi.unstubAllGlobals())

  function pane(scrollMax: number): HTMLElement {
    const el = document.createElement('div')
    Object.defineProperty(el, 'clientHeight', { value: 600 })
    el.getBoundingClientRect = () => ({ top: 100, bottom: 700 }) as DOMRect
    let top = 0
    Object.defineProperty(el, 'scrollTop', {
      get: () => top,
      set: (v: number) => (top = Math.max(0, Math.min(scrollMax, v))),
    })
    return el
  }

  function frames(): { run: (n: number) => void } {
    let pending: FrameRequestCallback | null = null
    let now = 0
    vi.stubGlobal('requestAnimationFrame', (cb: FrameRequestCallback) => {
      pending = cb
      return 1
    })
    vi.stubGlobal('cancelAnimationFrame', () => (pending = null))
    vi.spyOn(performance, 'now').mockImplementation(() => now)
    return {
      run(n) {
        for (let i = 0; i < n && pending; i++) {
          const cb = pending
          pending = null
          now += 16
          cb(now)
        }
      },
    }
  }

  it('keeps scrolling under a pointer held in the edge band and reports each step', () => {
    const clock = frames()
    const el = pane(10_000)
    const onScroll = vi.fn()
    const scroll = dragAutoscroll(el, onScroll)
    expect(scroll.track(900)).toBe(699)
    clock.run(5)
    expect(el.scrollTop).toBe(60)
    expect(onScroll).toHaveBeenCalledTimes(5)
    scroll.stop()
    clock.run(5)
    expect(el.scrollTop).toBe(60)
  })

  it('does nothing away from the edges and stops once the pane cannot scroll further', () => {
    const clock = frames()
    const el = pane(20)
    const onScroll = vi.fn()
    const scroll = dragAutoscroll(el, onScroll)
    expect(scroll.track(400)).toBe(400)
    clock.run(3)
    expect(el.scrollTop).toBe(0)
    scroll.track(699)
    clock.run(10)
    expect(el.scrollTop).toBe(20)
    expect(onScroll).toHaveBeenCalledTimes(2)
  })
})
