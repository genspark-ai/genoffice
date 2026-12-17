import { describe, expect, it } from 'vitest'
import {
  buildSteps,
  buildTriggerSteps,
  computeMediaCommands,
  fireTrigger,
  triggerSoundsAt,
} from '../src/renderer/animation-play'
import type { AnimationItem } from '../src/shared/ipc'

const item = (o: Partial<AnimationItem> & Pick<AnimationItem, 'sourceId'>): AnimationItem => ({
  targetName: 'Shape',
  effect: 'fade',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
  ...o,
})

describe('the sounds the show has reached', () => {
  const steps = buildSteps([
    item({ sourceId: 'a', sound: 'rId2' }),
    item({ sourceId: 'b', trigger: 'afterPrev', sound: 'rId3' }),
    item({ sourceId: 'c' }),
    item({ sourceId: 'd', sound: 'rId2' }),
  ])
  const sounds = (played: number, activeMs: number | null) =>
    computeMediaCommands(steps, played, activeMs).map((c) =>
      c.effect === 'sound' ? [c.sourceId, c.sound] : [c.sourceId, c.effect],
    )

  it('has none before the first click', () => {
    expect(sounds(0, null)).toEqual([])
  })

  it('starts each as its effect starts, not with the click of its step', () => {
    expect(sounds(0, 100)).toEqual([['a', 'rId2']])
    expect(sounds(0, 600)).toEqual([
      ['a', 'rId2'],
      ['b', 'rId3'],
    ])
  })

  it('goes on to the next step, past an effect without one', () => {
    expect(sounds(2, 50)).toEqual([
      ['a', 'rId2'],
      ['b', 'rId3'],
      ['d', 'rId2'],
    ])
  })
})

describe('the sounds of effects a click on an object starts', () => {
  const triggers = buildTriggerSteps([
    item({ sourceId: 'a', triggerId: 'btn', sound: 'rId2' }),
    item({ sourceId: 'b', triggerId: 'btn', trigger: 'afterPrev', sound: 'rId3' }),
    item({ sourceId: 'c', triggerId: 'btn' }),
  ])
  const steps = triggers.get('btn')!
  const at = (cur: ReturnType<typeof fireTrigger>, now: number) =>
    triggerSoundsAt(triggers, { btn: cur }, now)

  it('start as the running step reaches each effect', () => {
    const run = fireTrigger(steps, undefined, 1000)
    expect(at(run, 1000)).toEqual([])
    expect(at(run, 1100).map((s) => s.sound)).toEqual(['rId2'])
    expect(at(run, 1600).map((s) => s.sound)).toEqual(['rId2', 'rId3'])
  })

  it('are the same sounds from one frame to the next, and new ones when the step plays again', () => {
    const run = fireTrigger(steps, undefined, 1000)
    expect(at(run, 1100)[0]!.key).toBe(at(run, 1200)[0]!.key)
    const again = { played: 0, startedAt: 5000 }
    expect(at(again, 5100)[0]!.key).not.toBe(at(run, 1100)[0]!.key)
  })

  it('are all of a step that has ended since the frame before, however it ended', () => {
    const run = fireTrigger(steps, undefined, 1000)
    const ended = { played: 1, startedAt: null }
    // on its own, before any frame saw it past its first effect; or cut short by a second click
    expect(
      triggerSoundsAt(triggers, { btn: ended }, 9999, { btn: run }).map((s) => s.sound),
    ).toEqual(['rId2', 'rId3'])
    expect(
      triggerSoundsAt(triggers, { btn: fireTrigger(steps, run, 1001) }, 1001, { btn: run }),
    ).toHaveLength(2)
    // the same keys a frame of the running step gave them: none sounds twice
    expect(triggerSoundsAt(triggers, { btn: ended }, 9999, { btn: run })[0]!.key).toBe(
      at(run, 1100)[0]!.key,
    )
  })

  it('are none of a sequence started over, or of one that was not running', () => {
    const idle = { played: 1, startedAt: null }
    expect(triggerSoundsAt(triggers, { btn: idle }, 9999, { btn: idle })).toEqual([])
    expect(
      triggerSoundsAt(triggers, {}, 9999, { btn: fireTrigger(steps, undefined, 1000) }),
    ).toEqual([])
  })

  it('are none for a step that is not running', () => {
    expect(at({ played: 1, startedAt: null }, 9999)).toEqual([])
  })
})
