import { describe, it, expect } from 'vitest'
import {
  buildSteps,
  buildTriggerSteps,
  computeNodeStates,
  fireTrigger,
  hitTrigger,
  triggerCursorsOf,
  triggerSyncOf,
  withTriggerStates,
} from '../src/renderer/animation-play'
import { showAnimations } from '../src/renderer/slideshow-utils'
import type { AnimationItem } from '../src/shared/ipc'

const item = (
  o: Partial<AnimationItem> & Pick<AnimationItem, 'sourceId' | 'effect'>,
): AnimationItem => ({ targetName: 'Shape', trigger: 'onClick', durationMs: 500, delayMs: 0, ...o })

const ITEMS = [
  item({ sourceId: 'title', effect: 'fade' }),
  item({ sourceId: 'answer', effect: 'fade', triggerId: 'button' }),
  item({ sourceId: 'answer', effect: 'fadeOut', triggerId: 'button' }),
]
const node = (sourceId: string, x: number) => ({
  sourceId,
  type: 'shape',
  box: { x, y: 0, w: 100, h: 100 },
})

describe('effects on a trigger', () => {
  it('stay out of the steps a click anywhere advances', () => {
    const steps = buildSteps(ITEMS)
    expect(steps).toHaveLength(1)
    expect(steps[0]!.items.map((t) => t.item.sourceId)).toEqual(['title'])
  })

  it('form their own steps under the object that starts them', () => {
    const triggers = buildTriggerSteps(ITEMS)
    expect([...triggers.keys()]).toEqual(['button'])
    expect(triggers.get('button')).toHaveLength(2)
  })

  it('a click on the trigger plays the next step, cutting a running one short, and starts over at the end', () => {
    const steps = buildTriggerSteps(ITEMS).get('button')!
    const first = fireTrigger(steps, undefined, 1000)
    expect(first).toEqual({ played: 0, startedAt: 1000 })
    expect(fireTrigger(steps, first, 1100)).toEqual({ played: 1, startedAt: 1100 })
    expect(fireTrigger(steps, { played: 1, startedAt: 1100 }, 1200)).toEqual({
      played: 2,
      startedAt: null,
    })
    expect(fireTrigger(steps, { played: 1, startedAt: null }, 2000)).toEqual({
      played: 1,
      startedAt: 2000,
    })
    expect(fireTrigger(steps, { played: 2, startedAt: null }, 3000)).toEqual({
      played: 0,
      startedAt: 3000,
    })
  })

  it('an entrance waits hidden for its trigger while the slide itself advances', () => {
    const main = buildSteps(ITEMS)
    const triggers = buildTriggerSteps(ITEMS)
    const advanced = computeNodeStates(main, 1, null, 540, 960)
    const idle = withTriggerStates(advanced, triggers, {}, 0, 540, 960)
    expect(idle.get('title')!.hidden).toBe(false)
    expect(idle.get('answer')!.hidden).toBe(true)

    const playing = withTriggerStates(
      advanced,
      triggers,
      { button: { played: 0, startedAt: 0 } },
      250,
      540,
      960,
    )
    expect(playing.get('answer')!.hidden).toBe(false)
    expect(playing.get('answer')!.opacity).toBeGreaterThan(0)
    expect(playing.get('answer')!.opacity).toBeLessThan(1)

    const done = withTriggerStates(
      advanced,
      triggers,
      { button: { played: 1, startedAt: null } },
      0,
      540,
      960,
    )
    expect(done.get('answer')).toMatchObject({ hidden: false, opacity: 1 })
  })

  it('the click is taken only on the trigger object, and not while it is hidden', () => {
    const nodes = [node('title', 0), node('button', 200)]
    const ids = new Set(['button'])
    expect(hitTrigger(nodes, 250, 50, ids, new Map())).toBe('button')
    expect(hitTrigger(nodes, 50, 50, ids, new Map())).toBeNull()
    expect(hitTrigger(nodes, 250, 50, ids, new Map([['button', { hidden: true }]]))).toBeNull()
    const group = { sourceId: 'g', type: 'group', box: { x: 400, y: 0, w: 200, h: 200 } }
    // PowerPoint does not fire a trigger from a member of a group
    expect(
      hitTrigger([{ ...group, children: [node('button', 10)] }], 450, 50, ids, new Map()),
    ).toBeNull()
  })

  it('an object lying over the trigger takes the click; a hidden one does not', () => {
    const covered = [node('button', 200), node('cover', 250)]
    const ids = new Set(['button'])
    expect(hitTrigger(covered, 280, 50, ids, new Map())).toBeNull()
    expect(hitTrigger(covered, 220, 50, ids, new Map())).toBe('button')
    expect(hitTrigger(covered, 280, 50, ids, new Map([['cover', { hidden: true }]]))).toBe('button')
  })

  it("a group that is the trigger fires from any of its children; another group's child covers what is under it", () => {
    const group = { sourceId: 'g', type: 'group', box: { x: 400, y: 0, w: 200, h: 200 } }
    const grouped = [{ ...group, children: [node('part', 10)] }]
    expect(hitTrigger(grouped, 450, 50, new Set(['g']), new Map())).toBe('g')
    const under = [{ ...node('button', 400), box: { x: 400, y: 0, w: 200, h: 200 } }, ...grouped]
    const ids = new Set(['button'])
    expect(hitTrigger(under, 450, 50, ids, new Map())).toBeNull()
    // the part of the group's box none of its children fills lets the click through
    expect(hitTrigger(under, 450, 150, ids, new Map())).toBe('button')
  })

  it('with Show without animation the audience window shows the finished slide, as the presenter does', () => {
    const shown = showAnimations(ITEMS, { showAnimation: false })
    expect(buildSteps(shown)).toEqual([])
    expect(buildTriggerSteps(shown).size).toBe(0)
    // nothing waits hidden for a step the presenter never counts
    const states = withTriggerStates(
      computeNodeStates(buildSteps(shown), 0, null, 540, 960),
      buildTriggerSteps(shown),
      triggerCursorsOf({}, 0),
      0,
      540,
      960,
    )
    expect(states.size).toBe(0)
  })

  it('the presenter tells the audience window where each fired sequence stands', () => {
    const sync = triggerSyncOf({
      button: { played: 1, startedAt: 420 },
      other: { played: 2, startedAt: null },
    })
    expect(sync).toEqual({
      button: { played: 1, playing: true },
      other: { played: 2, playing: false },
    })
    // a running step starts over on the audience's own clock
    expect(triggerCursorsOf(sync, 9000)).toEqual({
      button: { played: 1, startedAt: 9000 },
      other: { played: 2, startedAt: null },
    })
    expect(triggerCursorsOf({}, 1)).toEqual({})
  })
})
