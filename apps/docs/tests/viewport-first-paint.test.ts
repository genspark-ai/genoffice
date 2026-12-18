import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { afterInitialViewportPaint } from '../src/renderer/editor/viewport-first-paint'

let frames: Map<number, FrameRequestCallback>
let id: number
beforeEach(() => {
  frames = new Map()
  id = 0
  vi.useFakeTimers()
  vi.spyOn(window, 'requestAnimationFrame').mockImplementation((cb) => {
    frames.set(++id, cb)
    return id
  })
  vi.spyOn(window, 'cancelAnimationFrame').mockImplementation((key) => {
    frames.delete(key)
  })
})
afterEach(() => {
  vi.restoreAllMocks()
  vi.useRealTimers()
})

function frame() {
  const current = Array.from(frames.values())
  frames.clear()
  current.forEach((cb) => cb(0))
}

it('waits for the page mount, then gives it a paint before background pagination', async () => {
  let mounted!: () => void
  let settled = false
  const pending = afterInitialViewportPaint(window, new AbortController().signal, (done) => {
    mounted = done
  }).then(() => {
    settled = true
  })
  frame()
  expect(frames.size).toBe(0)
  expect(settled).toBe(false)
  mounted()
  frame()
  await Promise.resolve()
  expect(settled).toBe(false)
  frame()
  await pending
  expect(settled).toBe(true)
})

it('cancels a superseded first page and releases a throttled frame after the mount', async () => {
  const abort = new AbortController()
  let mounted!: () => void
  const canceled = afterInitialViewportPaint(window, abort.signal, (done) => {
    mounted = done
  })
  const rejection = expect(canceled).rejects.toMatchObject({ name: 'AbortError' })
  mounted()
  abort.abort()
  await rejection
  expect(frames.size).toBe(0)

  const throttled = afterInitialViewportPaint(window, new AbortController().signal, (done) =>
    done(),
  )
  await vi.runAllTimersAsync()
  await throttled
  expect(frames.size).toBe(0)
})
