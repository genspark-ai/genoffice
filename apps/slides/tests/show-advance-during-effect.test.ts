import { describe, expect, it } from 'vitest'
import {
  advanceSteps,
  buildSteps,
  buildTriggerSteps,
  computeMediaCommands,
  computeNodeStates,
  fireTrigger,
  hasLiveRepeat,
  stepEnded,
  triggerStepsEnded,
  triggerSoundsAt,
  type StepCursor,
} from '../src/renderer/animation-play'
import { showClickAction } from '../src/renderer/slideshow-utils'
import type { AnimationItem } from '../src/shared/ipc'

const item = (o: Partial<AnimationItem> & Pick<AnimationItem, 'sourceId'>): AnimationItem => ({
  targetName: 'Shape',
  effect: 'fade',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
  ...o,
})
const idle: StepCursor = { played: 0, startedAt: null, starts: [] }

describe('advancing the show while an effect plays', () => {
  it('takes one press per click step, however fast the presses come', () => {
    const steps = buildSteps([
      item({ sourceId: 'a' }),
      item({ sourceId: 'b', trigger: 'withPrev' }),
      item({ sourceId: 'c' }),
      item({ sourceId: 'd' }),
    ])
    let cur: StepCursor | null = idle
    let presses = 0
    for (let now = 1000; cur; now += 10) {
      const next: StepCursor | null = advanceSteps(cur, steps.length, now)
      if (!next) break
      cur = next
      presses++
    }
    expect(presses).toBe(steps.length)
    expect(cur).toEqual({ played: 2, startedAt: 1020, starts: [1000, 1010] })
  })

  it('shows the step cut short at its end and starts the next from its beginning', () => {
    const steps = buildSteps([item({ sourceId: 'a' }), item({ sourceId: 'b' })])
    const first = advanceSteps(idle, steps.length, 1000)!
    const second = advanceSteps(first, steps.length, 1100)!
    expect(second).toMatchObject({ played: 1, startedAt: 1100 })
    const states = computeNodeStates(steps, second.played, 0, 540, 960)
    expect(states.get('a')).toEqual(computeNodeStates(steps, 2, null, 540, 960).get('a'))
    expect(states.get('b')).toEqual(computeNodeStates(steps, 1, 0, 540, 960).get('b'))
    expect(states.get('b')).not.toEqual(computeNodeStates(steps, 2, null, 540, 960).get('b'))
  })

  it('moves on from an automatic first step pressed through', () => {
    const steps = buildSteps([
      item({ sourceId: 'a', trigger: 'afterPrev' }),
      item({ sourceId: 'b' }),
    ])
    expect(steps[0]!.auto).toBe(true)
    const entered: StepCursor = { played: 0, startedAt: 500, starts: [] }
    expect(advanceSteps(entered, steps.length, 600)).toEqual({
      played: 1,
      startedAt: 600,
      starts: [500],
    })
  })

  it('leaves the slide on a press during the last step, unless the click is to stay', () => {
    const last: StepCursor = { played: 1, startedAt: 2000, starts: [1000] }
    expect(advanceSteps(last, 2, 2100)).toBeNull()
    expect(advanceSteps(last, 2, 2100, true)).toEqual({
      played: 2,
      startedAt: null,
      starts: [1000, 2000],
    })
    const over: StepCursor = { played: 2, startedAt: null, starts: [] }
    expect(advanceSteps(over, 2, 3000)).toBeNull()
    expect(advanceSteps(over, 2, 3000, true)).toBeNull()
    expect(advanceSteps(idle, 0, 3000, true)).toBeNull()
  })

  it('starts the sound of an effect skipped before it was reached', () => {
    const steps = buildSteps([
      item({ sourceId: 'a' }),
      item({ sourceId: 'b', trigger: 'afterPrev', sound: 'rId7' }),
      item({ sourceId: 'c' }),
    ])
    const first = advanceSteps(idle, steps.length, 1000)!
    expect(computeMediaCommands(steps, first.played, 100)).toEqual([])
    const second = advanceSteps(first, steps.length, 1100)!
    expect(computeMediaCommands(steps, second.played, 0)).toEqual([
      { sourceId: 'b', effect: 'sound', sound: 'rId7' },
    ])
  })

  it('keeps a repeating effect cut short going from when it began', () => {
    const steps = buildSteps([item({ sourceId: 'a' }), item({ sourceId: 'b' })])
    steps[0]!.items[0] = { ...steps[0]!.items[0]!, repeat: 'forever', cycleMs: 500 }
    const first = advanceSteps(idle, steps.length, 1000)!
    const second = advanceSteps(first, steps.length, 1100)!
    expect(second.starts).toEqual([1000])
    expect(hasLiveRepeat(steps, second.played, true, second.starts)).toBe(true)
  })
})

describe('clicking a trigger object while its effect plays', () => {
  const triggers = buildTriggerSteps([
    item({ sourceId: 'a', triggerId: 'btn', sound: 'rId2' }),
    item({ sourceId: 'b', triggerId: 'btn', sound: 'rId3' }),
  ])
  const steps = triggers.get('btn')!

  it('takes one click per step', () => {
    const first = fireTrigger(steps, undefined, 1000)
    const second = fireTrigger(steps, first, 1010)
    expect(second).toEqual({ played: 1, startedAt: 1010 })
    expect(fireTrigger(steps, second, 1020)).toEqual({ played: 2, startedAt: null })
  })

  it('sounds the step cut short before its sound was reached, once', () => {
    const first = fireTrigger(steps, undefined, 1000)
    const second = fireTrigger(steps, first, 1000)
    const fresh = triggerSoundsAt(triggers, { btn: second }, 1000, { btn: first })
    expect(fresh.map((s) => s.sound)).toEqual(['rId2'])
    expect(fresh[0]!.key).toBe(triggerSoundsAt(triggers, { btn: first }, 1100)[0]!.key)
  })
})

describe('a step ending on its own in the frame a press arrives', () => {
  it('does not end the step the press has just started', () => {
    const running: StepCursor = { played: 0, startedAt: 1000, starts: [] }
    const pressed = advanceSteps(running, 3, 1500)!
    expect(stepEnded(pressed, running)).toBe(pressed)
    expect(stepEnded(running, running)).toEqual({ played: 1, startedAt: null, starts: [1000] })
    // the same step started again later is another run
    expect(stepEnded({ ...running, startedAt: 2000 }, running).startedAt).toBe(2000)
  })

  it('leaves a trigger sequence clicked on in that frame on its new step', () => {
    const run = { played: 0, startedAt: 1000 }
    const clicked = { btn: { played: 1, startedAt: 1500 }, other: run }
    expect(
      triggerStepsEnded(clicked, [
        ['btn', run],
        ['other', run],
      ]),
    ).toEqual({
      btn: { played: 1, startedAt: 1500 },
      other: { played: 1, startedAt: null },
    })
  })
})

describe('a click on a slide with On Mouse Click off', () => {
  it('plays click animations and keeps the page; the end screen still takes the click', () => {
    expect(showClickAction(false, false)).toBe('steps')
    expect(showClickAction(false, true)).toBe('next')
    expect(showClickAction(true, false)).toBe('next')
    expect(showClickAction(undefined, false)).toBe('next')
  })
})
