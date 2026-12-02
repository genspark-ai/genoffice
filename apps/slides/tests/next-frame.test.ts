import { afterEach, describe, expect, it, vi } from 'vitest'
import { FRAME_WAIT_MS, nextFrame } from '../src/renderer/next-frame'

describe('nextFrame', () => {
  afterEach(() => {
    vi.useRealTimers()
    vi.unstubAllGlobals()
  })

  it('goes on after a short wait in a window that is given no frames', async () => {
    vi.useFakeTimers()
    // a hidden or covered window: the callback is taken and never called
    vi.stubGlobal('requestAnimationFrame', () => 1)
    let done = false
    void nextFrame().then(() => (done = true))
    await vi.advanceTimersByTimeAsync(FRAME_WAIT_MS - 1)
    expect(done).toBe(false)
    await vi.advanceTimersByTimeAsync(1)
    expect(done).toBe(true)
  })

  it('takes the frame when one comes first', async () => {
    vi.useFakeTimers()
    let frame: (() => void) | undefined
    vi.stubGlobal('requestAnimationFrame', (cb: () => void) => {
      frame = cb
      return 1
    })
    let done = false
    void nextFrame().then(() => (done = true))
    frame!()
    await vi.advanceTimersByTimeAsync(0)
    expect(done).toBe(true)
    // the timer it raced is cleared: nothing is left pending
    expect(vi.getTimerCount()).toBe(0)
  })
})
