import { beforeEach, describe, expect, it, vi } from 'vitest'
import {
  addAnimation,
  animSubjectOf,
  animSubjects,
  applyAnimation,
  applyAnimPainter,
  applyDrawnMotionPath,
  applyMotionPath,
  pathDrawTargets,
  deleteAnimation,
  moveAnimation,
  paintableAnimations,
  patchAnimTiming,
  setAnimMotionPath,
  setAnimTrigger,
  toggleAnimPainter,
} from '../src/renderer/animation-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import type { AnimationItem } from '../src/shared/ipc'

const item = (patch: Partial<AnimationItem>): AnimationItem => ({
  sourceId: 'outer',
  targetName: '',
  effect: 'fade',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
  ...patch,
})
/** an effect a file wrote against member "d" of the group "outer" */
const onMember = (patch: Partial<AnimationItem> = {}): AnimationItem =>
  item({ sourceId: 'd', groupId: 'outer', targetName: 'D', presetXml: '<p:par/>', ...patch })

const setAnimations = vi.fn()
beforeEach(() => {
  setAnimations.mockReset().mockResolvedValue(true)
  ;(globalThis as { window: unknown }).window = {
    slidesApi: { setAnimations, getAnimations: vi.fn().mockResolvedValue([]) },
  }
})

const lines = (n: number) => Array.from({ length: n }, () => ({ paraStart: true }))
const nodes = [
  {
    sourceId: 'outer',
    type: 'group',
    children: [
      { sourceId: 'a', type: 'shape' },
      {
        sourceId: 'inner',
        type: 'group',
        children: [{ sourceId: 'd', type: 'shape', text: { lines: lines(3) } }],
      },
    ],
  },
  { sourceId: 'solo', type: 'shape', text: { lines: lines(2) } },
  { sourceId: 'other', type: 'group', children: [{ sourceId: 'x', type: 'shape' }] },
]

function context(patch: Partial<ActionCtx>) {
  const ctx = {
    animations: [],
    animPainter: null,
    selectedIds: ['d'],
    timingIdx: -1,
    selAnim: -1,
    current: 0,
    animSequence: 'byParagraph',
    autoPreview: true,
    slides: [{ nodes }],
    setAnimations: vi.fn(),
    setAnimPainter: vi.fn(),
    setAnimSequence: vi.fn(),
    setDirty: vi.fn(),
    setSelAnim: vi.fn(),
    setSelectedIds: vi.fn(),
    setSelAnims: vi.fn(),
    selAnims: (patch.selAnim ?? -1) >= 0 ? [patch.selAnim!] : [],
    setStatus: vi.fn(),
    setHoverAnim: vi.fn(),
    ...patch,
  }
  return ctx as unknown as ActionCtx & {
    setHoverAnim: ReturnType<typeof vi.fn>
    setAnimPainter: ReturnType<typeof vi.fn>
  }
}
const wire = ({ targetName: _name, ...rest }: AnimationItem) => rest
const sent = () => setAnimations.mock.calls[0]![0].items as AnimationItem[]
const targets = (list: AnimationItem[]) =>
  list.map((a) => [a.sourceId, a.groupId ?? null, a.effect])

describe('the Animations tab with a member of a group selected', () => {
  it('works on the top-level group, once however many of its members are selected', () => {
    const ctx = context({})
    expect(animSubjectOf(ctx, 'd')).toBe('outer')
    expect(animSubjectOf(ctx, 'inner')).toBe('outer')
    expect(animSubjectOf(ctx, 'outer')).toBe('outer')
    expect(animSubjectOf(ctx, 'solo')).toBe('solo')
    expect(animSubjects(context({ selectedIds: ['a', 'd', 'solo', 'x'] }))).toEqual([
      'outer',
      'solo',
      'other',
    ])
  })

  it('a gallery effect goes on the group, whole, after the effects it has', () => {
    const kept = onMember()
    const ctx = context({
      animations: [item({ effect: 'wipe' }), kept, item({ sourceId: 'solo' })],
    })
    applyAnimation(ctx, 'flyIn')
    expect(targets(sent())).toEqual([
      ['outer', null, 'wipe'],
      ['d', 'outer', 'fade'],
      ['solo', null, 'fade'],
      ['outer', null, 'flyIn'],
    ])
    expect(sent()[1]!.presetXml).toBe(kept.presetXml)
    expect(sent()[3]).not.toHaveProperty('paragraph')
    expect(ctx.setHoverAnim.mock.calls[0]![0].items.map((a: AnimationItem) => a.sourceId)).toEqual([
      'outer',
    ])
  })

  it('with an effect selected in the pane that effect alone becomes the new one, where it is', () => {
    const page = [item({ effect: 'wipe' }), onMember(), item({ sourceId: 'solo' })]
    applyAnimation(context({ animations: page, selAnim: 0 }), 'flyIn')
    expect(targets(sent())).toEqual([
      ['outer', null, 'flyIn'],
      ['d', 'outer', 'fade'],
      ['solo', null, 'fade'],
    ])
    setAnimations.mockClear()
    // the effect a file put on a member stays on that member
    applyAnimation(context({ animations: page, selAnim: 1, selectedIds: [] }), 'spin')
    expect(targets(sent())).toEqual([
      ['outer', null, 'wipe'],
      ['d', 'outer', 'spin'],
      ['solo', null, 'fade'],
    ])
    expect(sent()[1]).not.toHaveProperty('presetXml')
  })

  it('Add Animation, a path from the gallery and a drawn path go on the group', () => {
    const add = context({ animations: [onMember()] })
    addAnimation(add, 'spin')
    expect(targets(sent())).toEqual([
      ['d', 'outer', 'fade'],
      ['outer', null, 'spin'],
    ])
    setAnimations.mockClear()
    applyMotionPath(context({}), 'M 0 0 L 0.25 0 E')
    expect(targets(sent())).toEqual([['outer', null, 'motionPath']])
    setAnimations.mockClear()
    const drawn = context({})
    expect(pathDrawTargets(drawn)).toEqual({ sourceIds: ['outer'], rows: null })
    applyDrawnMotionPath(drawn, { outer: 'M 0 0 L 0 0.1 E' })
    expect(targets(sent())).toEqual([['outer', null, 'motionPath']])
  })

  it("the painter picks up the group's animations and paints the group of a clicked member", () => {
    const animations = [
      item({ effect: 'wipe' }),
      onMember(),
      item({ sourceId: 'solo', effect: 'spin' }),
    ]
    const from = context({ animations })
    expect(paintableAnimations(from)).toEqual([animations[0]])
    toggleAnimPainter(from)
    expect(from.setAnimPainter).toHaveBeenCalledWith([animations[0]])
    // the member's own effect is not the selection's
    expect(paintableAnimations(context({ animations: [onMember()] }))).toEqual([])
    expect(paintableAnimations(context({ animations, selectedIds: ['a', 'd'] }))).toHaveLength(1)
    expect(paintableAnimations(context({ animations, selectedIds: ['a', 'solo'] }))).toEqual([])

    const onto = context({ animations, animPainter: [animations[2]!], selectedIds: ['solo'] })
    applyAnimPainter(onto, 'd')
    expect(targets(sent())).toEqual([
      ['d', 'outer', 'fade'],
      ['solo', null, 'spin'],
      ['outer', null, 'spin'],
    ])
  })

  it('a trigger picked from the list is a top-level object', () => {
    const ctx = context({
      animations: [onMember({ triggerId: 'a', triggerGroupId: 'outer', triggerName: 'A' })],
      timingIdx: 0,
    })
    setAnimTrigger(ctx, 'solo')
    expect(sent()[0]).toMatchObject({ sourceId: 'd', groupId: 'outer', triggerId: 'solo' })
    expect(sent()[0]).not.toHaveProperty('triggerGroupId')
  })
})

describe('an effect a file put on a member, edited from the pane', () => {
  const page = [
    item({ sourceId: 'solo' }),
    onMember({ effect: 'motionPath', motionPath: 'M 0 0 L 0.25 0 E' }),
    item({ effect: 'spin' }),
  ]
  const ctx = () => context({ animations: page, timingIdx: 1, selAnim: 1, selectedIds: [] })

  it('keeps its target through Start, Duration, Delay and a new path', () => {
    patchAnimTiming(ctx(), { trigger: 'afterPrev', delayMs: 250 })
    expect(sent()[1]).toEqual({ ...wire(page[1]!), trigger: 'afterPrev', delayMs: 250 })
    setAnimations.mockClear()
    patchAnimTiming(ctx(), { durationMs: 3000 })
    expect(sent()[1]).toMatchObject({ sourceId: 'd', groupId: 'outer', durationMs: 3000 })
    setAnimations.mockClear()
    setAnimMotionPath(ctx(), 'M 0 0 L 0 0.25 E')
    expect(sent()[1]).toMatchObject({
      sourceId: 'd',
      groupId: 'outer',
      motionPath: 'M 0 0 L 0 0.25 E',
    })
    expect(sent()[0]).toEqual(wire(page[0]!))
    expect(sent()[2]).toEqual(wire(page[2]!))
  })

  it('keeps its target when moved, and goes alone when removed', () => {
    moveAnimation(ctx(), 1, -1)
    expect(targets(sent())).toEqual([
      ['d', 'outer', 'motionPath'],
      ['solo', null, 'fade'],
      ['outer', null, 'spin'],
    ])
    setAnimations.mockClear()
    deleteAnimation(ctx(), 1)
    expect(targets(sent())).toEqual([
      ['solo', null, 'fade'],
      ['outer', null, 'spin'],
    ])
  })
})
