import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { runWhenInputIdle } from '../src/renderer/input-idle'

const key = () => window.dispatchEvent(new KeyboardEvent('keydown', { key: 'a' }))

describe('runWhenInputIdle', () => {
  beforeEach(() => {
    vi.useFakeTimers()
    // well past any input an earlier test left behind
    vi.advanceTimersByTime(60_000)
  })
  afterEach(() => vi.useRealTimers())

  it('runs at once when the user has been quiet', () => {
    const task = vi.fn()
    runWhenInputIdle(task)
    expect(task).toHaveBeenCalledTimes(1)
  })

  it('counts the typing done before work was first asked for', () => {
    // the module listens from import: this key precedes any request
    key()
    vi.advanceTimersByTime(500)
    const task = vi.fn()
    runWhenInputIdle(task, { idleMs: 1500 })
    expect(task).not.toHaveBeenCalled()
    vi.advanceTimersByTime(1000)
    expect(task).toHaveBeenCalledTimes(1)
  })

  it('waits for a pause in the typing', () => {
    const task = vi.fn()
    key()
    runWhenInputIdle(task, { idleMs: 1500 })
    expect(task).not.toHaveBeenCalled()
    vi.advanceTimersByTime(1000)
    key()
    vi.advanceTimersByTime(1400)
    expect(task).not.toHaveBeenCalled()
    vi.advanceTimersByTime(200)
    expect(task).toHaveBeenCalledTimes(1)
  })

  it('runs after the longest wait even while the user keeps typing', () => {
    const task = vi.fn()
    key()
    runWhenInputIdle(task, { idleMs: 1500, maxWaitMs: 5000 })
    for (let t = 0; t < 4900; t += 700) {
      vi.advanceTimersByTime(700)
      key()
    }
    expect(task).not.toHaveBeenCalled()
    vi.advanceTimersByTime(700)
    expect(task).toHaveBeenCalledTimes(1)
  })

  it('takes a held pointer as input until it is released', () => {
    const task = vi.fn()
    window.dispatchEvent(new Event('pointerdown'))
    runWhenInputIdle(task, { idleMs: 1500, maxWaitMs: 60_000 })
    vi.advanceTimersByTime(10_000)
    expect(task).not.toHaveBeenCalled()
    window.dispatchEvent(new Event('pointerup'))
    vi.advanceTimersByTime(1400)
    expect(task).not.toHaveBeenCalled()
    vi.advanceTimersByTime(1600)
    expect(task).toHaveBeenCalledTimes(1)
  })

  it('keeps a pointer held when a control inside the page loses focus', () => {
    const task = vi.fn()
    const button = document.body.appendChild(document.createElement('button'))
    window.dispatchEvent(new Event('pointerdown'))
    button.dispatchEvent(new Event('blur'))
    runWhenInputIdle(task, { idleMs: 1500, maxWaitMs: 60_000 })
    vi.advanceTimersByTime(10_000)
    expect(task).not.toHaveBeenCalled()
    window.dispatchEvent(new Event('blur'))
    vi.advanceTimersByTime(1600)
    expect(task).toHaveBeenCalledTimes(1)
    button.remove()
  })

  it('counts the pause from the end of what the caller calls busy', () => {
    const task = vi.fn()
    let composing = true
    runWhenInputIdle(task, { idleMs: 1500, maxWaitMs: 60_000, busy: () => composing })
    vi.advanceTimersByTime(10_000)
    expect(task).not.toHaveBeenCalled()
    // committed from the candidate window: no event reaches the page
    composing = false
    vi.advanceTimersByTime(1200)
    expect(task).not.toHaveBeenCalled()
    vi.advanceTimersByTime(600)
    expect(task).toHaveBeenCalledTimes(1)
  })

  it('does not run once cancelled', () => {
    const task = vi.fn()
    key()
    const cancel = runWhenInputIdle(task)
    cancel()
    vi.advanceTimersByTime(60_000)
    expect(task).not.toHaveBeenCalled()
  })
})
