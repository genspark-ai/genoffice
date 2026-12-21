import { describe, expect, it } from 'vitest'
import {
  createYielding,
  HELD_MAX_MS,
  readsTheScreen,
  RESUME_MS,
} from '../src/main/voice/voice-yield'

function clocked(busy: () => boolean = () => false) {
  let now = 10_000
  const waits: boolean[] = []
  const yielding = createYielding({
    now: () => now,
    pause: async (ms) => {
      now += ms
    },
    busy,
    onWait: (waiting, forInput) => waits.push(waiting && forInput),
  })
  return { yielding, waits, at: () => now, pass: (ms: number) => (now += ms) }
}

const live = new AbortController().signal

describe('yielding to the user', () => {
  it('lets an action through at once when the user has done nothing', async () => {
    const { yielding, waits, at } = clocked()
    const began = at()
    await yielding.quiet(live)
    expect(at()).toBe(began)
    expect(waits).toEqual([])
    expect(yielding.took()).toBe(false)
  })

  it('waits until the user has been quiet, and says they worked the screen once', async () => {
    const { yielding, waits, at, pass } = clocked()
    yielding.input(false)
    pass(400)
    const began = at()
    await yielding.quiet(live)
    expect(at() - began).toBeGreaterThanOrEqual(RESUME_MS - 400)
    expect(at() - began).toBeLessThan(RESUME_MS)
    expect(waits).toEqual([true, false])
    expect(yielding.took()).toBe(true)
    expect(yielding.took()).toBe(true)
    const stamp = yielding.stamp()
    yielding.input(false)
    yielding.read(stamp)
    expect(yielding.took()).toBe(true)
    yielding.read(yielding.stamp())
    expect(yielding.took()).toBe(false)
  })

  it('waits for input in the voice window without calling the screen changed', async () => {
    const { yielding, at } = clocked()
    yielding.input(true)
    const began = at()
    await yielding.quiet(live)
    expect(at() - began).toBeGreaterThanOrEqual(RESUME_MS)
    expect(yielding.took()).toBe(false)
  })

  it('waits while a sentence is being said and goes on when it ends', async () => {
    const clock = clocked(() => clock.at() < 10_700)
    await clock.yielding.quiet(live)
    expect(clock.at()).toBe(10_700)
  })

  it('is not held for good by a sentence that never ends, and not again by the same one', async () => {
    const { yielding, at } = clocked(() => true)
    const began = at()
    await yielding.quiet(live)
    expect(at() - began).toBeGreaterThanOrEqual(HELD_MAX_MS)
    const again = at()
    await yielding.quiet(live)
    expect(at()).toBe(again)
  })

  it('says the wait is for the mouse once it becomes one', async () => {
    let now = 10_000
    const waits: boolean[] = []
    const yielding = createYielding({
      now: () => now,
      pause: async (ms) => {
        now += ms
        if (now === 10_300) yielding.input(false)
      },
      busy: () => now < 10_500,
      onWait: (waiting, forInput) => waits.push(waiting && forInput),
    })
    await yielding.quiet(live)
    expect(waits).toEqual([false, true, false])
    expect(now).toBe(10_300 + RESUME_MS)
  })

  it("tells a reading of the screen from a reading of a window's text", () => {
    expect(readsTheScreen('look_screen', {})).toBe(true)
    expect(readsTheScreen('read_window', { find: 'Save' })).toBe(true)
    expect(readsTheScreen('read_window', { whole: true })).toBe(false)
    expect(readsTheScreen('press_control', {})).toBe(false)
  })

  it('stops waiting when the command is stopped', async () => {
    const { yielding } = clocked(() => true)
    const stopped = new AbortController()
    stopped.abort()
    await expect(yielding.quiet(stopped.signal)).rejects.toThrow()
  })
})
