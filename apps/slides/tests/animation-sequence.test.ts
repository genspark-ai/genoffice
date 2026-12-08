import { beforeEach, describe, expect, it, vi } from 'vitest'
import {
  addAnimation,
  animPaneLines,
  animSequenceOf,
  applyAnimation,
  applyDrawnMotionPath,
  applyMotionPath,
  deleteAnimation,
  effectSteps,
  galleryEffectOf,
  mixedAnimTiming,
  movableAnimRows,
  moveAnimation,
  patchAnimTiming,
  pathDrawTargets,
  pickAnimLine,
  pickAnimRows,
  sequenceItems,
  setAnimSequence,
  setAnimTrigger,
  shownAnimSequence,
  timingRowOf,
} from '../src/renderer/animation-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import type { AnimationItem } from '../src/shared/ipc'

const item = (patch: Partial<AnimationItem>): AnimationItem => ({
  sourceId: 'a',
  targetName: 'a',
  effect: 'fade',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
  ...patch,
})

const setAnimations = vi.fn()
beforeEach(() => {
  setAnimations.mockReset().mockResolvedValue(true)
  ;(globalThis as { window: unknown }).window = {
    slidesApi: { setAnimations, getAnimations: vi.fn().mockResolvedValue([]) },
  }
})

/** a context whose shape "a" holds three paragraphs and "b" a single one */
function context(patch: Partial<ActionCtx>) {
  const lines = (n: number) => Array.from({ length: n }, () => ({ paraStart: true }))
  const nodes = [
    { sourceId: 'a', type: 'text', text: { lines: lines(3) } },
    { sourceId: 'b', type: 'shape', text: { lines: lines(1) } },
    { sourceId: 'pic', type: 'picture' },
  ]
  const ctx = {
    animations: [],
    selectedIds: ['a'],
    timingIdx: -1,
    current: 0,
    animSequence: 'asOne',
    autoPreview: false,
    slides: [{ nodes }],
    setAnimations: vi.fn(),
    setAnimSequence: vi.fn(),
    setDirty: vi.fn(),
    setSelAnim: vi.fn(),
    setSelAnims: vi.fn(),
    setSelectedIds: vi.fn(),
    selAnims: (patch.selAnim ?? -1) >= 0 ? [patch.selAnim!] : [],
    setStatus: vi.fn(),
    setHoverAnim: vi.fn(),
    ...patch,
  }
  return ctx as unknown as ActionCtx & { setHoverAnim: ReturnType<typeof vi.fn> }
}
const sent = () => setAnimations.mock.calls[0]![0].items as AnimationItem[]
const shape = (list: AnimationItem[]) =>
  list.map((a) => [a.sourceId, a.effect, a.paragraph ?? null, a.trigger])

describe('Effect Options > Sequence', () => {
  it('lays one effect out as one object, all paragraphs at once, or one click each', () => {
    expect(shape(sequenceItems(item({}), 'asOne', 3))).toEqual([['a', 'fade', null, 'onClick']])
    expect(shape(sequenceItems(item({}), 'allAtOnce', 3))).toEqual([
      ['a', 'fade', 0, 'onClick'],
      ['a', 'fade', 1, 'withPrev'],
      ['a', 'fade', 2, 'withPrev'],
    ])
    expect(shape(sequenceItems(item({}), 'byParagraph', 3))).toEqual([
      ['a', 'fade', 0, 'onClick'],
      ['a', 'fade', 1, 'onClick'],
      ['a', 'fade', 2, 'onClick'],
    ])
    // a single paragraph has nothing to split
    expect(sequenceItems(item({ paragraph: 0 }), 'byParagraph', 1)).toEqual([item({})])
  })

  it('reads the choice back from the steps of an effect', () => {
    for (const mode of ['asOne', 'allAtOnce', 'byParagraph'] as const) {
      expect(animSequenceOf(sequenceItems(item({}), mode, 3))).toBe(mode)
    }
    expect(animSequenceOf([])).toBe('asOne')
  })

  it('the steps of one effect are the selected step and the paragraph steps next to it', () => {
    const page = [
      item({ sourceId: 'b' }),
      item({ paragraph: 0 }),
      item({ paragraph: 1 }),
      item({ paragraph: 2 }),
      item({ effect: 'wipe' }),
      item({ paragraph: 0 }),
      item({ paragraph: 1, triggerId: 'x' }),
    ]
    expect(effectSteps(page, 2)).toEqual(page.slice(1, 4))
    expect(effectSteps(page, 1)).toEqual(page.slice(1, 4))
    expect(effectSteps(page, 5)).toEqual([page[5]])
    expect(effectSteps(page, 9)).toEqual([])
  })

  it('a second effect of the same kind on the shape is laid out again with the first, each in its place', () => {
    const animations = [
      item({ durationMs: 700 }),
      item({ sourceId: 'b' }),
      item({ durationMs: 900 }),
    ]
    setAnimSequence(context({ animations, timingIdx: 0 }), 'byParagraph')
    expect(sent().map((a) => [a.sourceId, a.paragraph ?? null, a.durationMs])).toEqual([
      ['a', 0, 700],
      ['a', 1, 700],
      ['a', 2, 700],
      ['b', null, 500],
      ['a', 0, 900],
      ['a', 1, 900],
      ['a', 2, 900],
    ])
  })

  // PowerPoint for Mac: As One Object chosen on the second effect turned the first back as well
  it('every effect of the shape folds back together, whichever one is shown', () => {
    const animations = [
      ...sequenceItems(item({ durationMs: 700 }), 'byParagraph', 3),
      item({ sourceId: 'b', paragraph: 0 }),
      ...sequenceItems(item({ effect: 'wipe', durationMs: 900 }), 'allAtOnce', 3),
    ]
    setAnimSequence(context({ animations, timingIdx: 5 }), 'asOne')
    expect(sent().map((a) => [a.sourceId, a.effect, a.paragraph ?? null, a.durationMs])).toEqual([
      ['a', 'fade', null, 700],
      ['b', 'fade', 0, 500],
      ['a', 'wipe', null, 900],
    ])
  })

  it('an effect already laid out the chosen way keeps what the file wrote for it', () => {
    const kept = item({ effect: 'wipe', presetXml: '<p:par/>' })
    const animations = [...sequenceItems(item({}), 'allAtOnce', 3), kept]
    setAnimSequence(context({ animations, timingIdx: 0 }), 'asOne')
    expect(shape(sent())).toEqual([
      ['a', 'fade', null, 'onClick'],
      ['a', 'wipe', null, 'onClick'],
    ])
    expect(sent()[1]!.presetXml).toBe('<p:par/>')
  })

  // PowerPoint for Mac: a shape built By Paragraph takes a new effect All at Once
  it('a shape with an effect by paragraph takes a new effect with its paragraphs all at once', () => {
    for (const mode of ['byParagraph', 'allAtOnce'] as const) {
      setAnimations.mockClear()
      const animations = sequenceItems(item({}), mode, 3)
      addAnimation(context({ animations, timingIdx: 2, animSequence: 'byParagraph' }), 'wipe')
      expect(shape(sent().slice(3))).toEqual([
        ['a', 'wipe', 0, 'onClick'],
        ['a', 'wipe', 1, 'withPrev'],
        ['a', 'wipe', 2, 'withPrev'],
      ])
      expect(shape(sent().slice(0, 3))).toEqual(shape(animations))
    }
  })

  it('a shape with no effect, or only effects as one object, takes a new one as one object whatever was chosen last', () => {
    addAnimation(context({ animSequence: 'byParagraph' }), 'wipe')
    expect(shape(sent())).toEqual([['a', 'wipe', null, 'onClick']])
    setAnimations.mockClear()
    const animations = [item({}), ...sequenceItems(item({ sourceId: 'c' }), 'byParagraph', 3)]
    const ctx = context({ animations, timingIdx: 2, animSequence: 'allAtOnce' })
    expect(shownAnimSequence(ctx)).toBe('byParagraph')
    addAnimation(ctx, 'zoom')
    expect(shape(sent().slice(animations.length))).toEqual([['a', 'zoom', null, 'onClick']])
  })

  it('one split effect among several is enough, whichever effect is shown', () => {
    const animations = [
      item({ effect: 'wipe' }),
      ...sequenceItems(item({ effect: 'flyIn' }), 'byParagraph', 3),
      item({}),
    ]
    for (const timingIdx of [0, 2, 4]) {
      setAnimations.mockClear()
      applyAnimation(context({ animations, timingIdx }), 'zoom')
      expect(shape(sent().slice(animations.length))).toEqual([
        ['a', 'zoom', 0, 'onClick'],
        ['a', 'zoom', 1, 'withPrev'],
        ['a', 'zoom', 2, 'withPrev'],
      ])
    }
  })

  // PowerPoint for Mac, four shapes selected: one effect each, the first On Click, the rest With Previous
  it('with several shapes selected each answers for itself, and only the first waits for a click', () => {
    const animations = [
      ...sequenceItems(item({}), 'byParagraph', 3),
      item({ sourceId: 'b' }),
      ...sequenceItems(item({ sourceId: 'c' }), 'allAtOnce', 3),
    ]
    const nodes = ['b', 'c', 'a', 'pic'].map((sourceId) => ({
      sourceId,
      type: 'text',
      text: { lines: [{ paraStart: true }, { paraStart: true }, { paraStart: true }] },
    }))
    const ctx = context({
      animations,
      selectedIds: ['b', 'c', 'a', 'pic'],
      timingIdx: 3,
      animSequence: 'byParagraph',
      slides: [{ nodes }] as unknown as ActionCtx['slides'],
    })
    addAnimation(ctx, 'zoom')
    expect(shape(sent().slice(animations.length))).toEqual([
      ['b', 'zoom', null, 'onClick'],
      ['c', 'zoom', 0, 'withPrev'],
      ['c', 'zoom', 1, 'withPrev'],
      ['c', 'zoom', 2, 'withPrev'],
      ['a', 'zoom', 0, 'withPrev'],
      ['a', 'zoom', 1, 'withPrev'],
      ['a', 'zoom', 2, 'withPrev'],
      ['pic', 'zoom', null, 'withPrev'],
    ])
  })

  it('a paragraph step moved away from its effect in the pane is an effect of its own', () => {
    const [p0, p1, p2] = sequenceItems(item({}), 'byParagraph', 3)
    const animations = [p0!, p1!, item({ sourceId: 'b' }), p2!]
    expect(effectSteps(animations, 3)).toEqual([p2])
    setAnimSequence(context({ animations, timingIdx: 0 }), 'asOne')
    expect(shape(sent())).toEqual([
      ['a', 'fade', null, 'onClick'],
      ['b', 'fade', null, 'onClick'],
      ['a', 'fade', 2, 'onClick'],
    ])
  })

  it('a paragraph step moved away is not laid out as a second copy of its effect, unless it is the one shown', () => {
    const [p0, p1, p2] = sequenceItems(item({}), 'byParagraph', 3)
    const animations = [p0!, p1!, item({ sourceId: 'b' }), p2!]
    setAnimSequence(context({ animations, timingIdx: 0 }), 'allAtOnce')
    expect(shape(sent())).toEqual([
      ['a', 'fade', 0, 'onClick'],
      ['a', 'fade', 1, 'withPrev'],
      ['a', 'fade', 2, 'withPrev'],
      ['b', 'fade', null, 'onClick'],
      ['a', 'fade', 2, 'onClick'],
    ])
    setAnimations.mockClear()
    setAnimSequence(
      context({ animations: [item({ sourceId: 'b' }), p2!], timingIdx: 1 }),
      'byParagraph',
    )
    expect(shape(sent()).slice(1)).toEqual([
      ['a', 'fade', 0, 'onClick'],
      ['a', 'fade', 1, 'onClick'],
      ['a', 'fade', 2, 'onClick'],
    ])
  })

  it('lays the effect shown out again in place, keeping its timing and its neighbours', () => {
    const animations = [
      item({ sourceId: 'b' }),
      item({ durationMs: 900, direction: 'left', effect: 'flyIn' }),
      item({ effect: 'wipe' }),
    ]
    const ctx = context({ animations, timingIdx: 1 })
    setAnimSequence(ctx, 'byParagraph')
    expect(ctx.setAnimSequence).toHaveBeenCalledWith('byParagraph')
    expect(shape(sent())).toEqual([
      ['b', 'fade', null, 'onClick'],
      ['a', 'flyIn', 0, 'onClick'],
      ['a', 'flyIn', 1, 'onClick'],
      ['a', 'flyIn', 2, 'onClick'],
      ['a', 'wipe', 0, 'onClick'],
      ['a', 'wipe', 1, 'onClick'],
      ['a', 'wipe', 2, 'onClick'],
    ])
    expect(
      sent()
        .slice(1, 4)
        .every((a) => a.durationMs === 900 && a.direction === 'left'),
    ).toBe(true)
  })

  it('folds a by-paragraph effect back into one object', () => {
    const animations = [...sequenceItems(item({}), 'allAtOnce', 3), item({ sourceId: 'b' })]
    setAnimSequence(context({ animations, timingIdx: 2 }), 'asOne')
    expect(shape(sent())).toEqual([
      ['a', 'fade', null, 'onClick'],
      ['b', 'fade', null, 'onClick'],
    ])
  })

  it('changes nothing in the file when the effect is already laid out that way, or none is shown', () => {
    const animations = sequenceItems(item({}), 'byParagraph', 3)
    setAnimSequence(context({ animations, timingIdx: 0 }), 'byParagraph')
    const none = context({})
    setAnimSequence(none, 'allAtOnce')
    expect(setAnimations).not.toHaveBeenCalled()
    expect(none.setAnimSequence).toHaveBeenCalledWith('allAtOnce')
  })
})

// PowerPoint for Mac: effects picked from the galleries with the shape selected pile up on it
describe('a gallery effect on a shape that already has one', () => {
  it('is added after it, from the same gallery or another', () => {
    const animations = [item({ effect: 'spin' }), item({ sourceId: 'b' })]
    applyAnimation(context({ animations, selAnim: -1 }), 'teeter')
    expect(shape(sent())).toEqual([
      ['a', 'spin', null, 'onClick'],
      ['b', 'fade', null, 'onClick'],
      ['a', 'teeter', null, 'onClick'],
    ])
  })

  it('an index the pane no longer shows as selected does not make it replace them', () => {
    const animations = [item({ effect: 'spin' })]
    applyAnimation(context({ animations, selAnim: 1 }), 'teeter')
    expect(shape(sent()).map((a) => a[1])).toEqual(['spin', 'teeter'])
    setAnimations.mockClear()
    applyAnimation(context({ animations, selAnim: 0 }), 'teeter')
    expect(shape(sent()).map((a) => a[1])).toEqual(['teeter'])
  })

  it('is the selected effect once the list is read back, so the next pick replaces it', async () => {
    const triggered = item({ sourceId: 'b', triggerId: 'pic' })
    const ctx = context({ animations: [item({ sourceId: 'b' }), triggered], selAnim: -1 })
    // the list is read back with the effect on a trigger last
    const read = [item({ sourceId: 'b' }), item({ effect: 'flyIn' }), triggered]
    window.slidesApi.getAnimations = vi.fn().mockResolvedValue(read)
    applyAnimation(ctx, 'flyIn')
    // until then no row is selected: the index would name a row of the list before the change
    expect(ctx.setSelAnim).toHaveBeenLastCalledWith(-1)
    await vi.waitFor(() => expect(ctx.setSelAnims).toHaveBeenCalledTimes(1))
    const late = vi.mocked(ctx.setSelAnims).mock.lastCall![0] as (sel: number[]) => number[]
    expect(late([])).toEqual([1])
    // a row picked in the pane before the read-back stays selected
    expect(late([0])).toEqual([0])
    setAnimations.mockClear()
    applyAnimation(context({ animations: read, selAnim: 1 }), 'spin')
    setAnimations.mockClear()
    const spun = read.map((a, i) => (i === 1 ? item({ effect: 'spin', durationMs: 2000 }) : a))
    applyAnimation(context({ animations: spun, selAnim: 1 }), 'teeter')
    expect(shape(sent())).toEqual([
      ['b', 'fade', null, 'onClick'],
      ['a', 'teeter', null, 'onClick'],
      ['b', 'fade', null, 'onClick'],
    ])
  })

  it('picked for several shapes at once it leaves every new row selected', async () => {
    const triggered = item({ sourceId: 'b', triggerId: 'pic' })
    const ctx = context({ animations: [item({}), triggered], selectedIds: ['a', 'b'] })
    const read = [item({}), item({ effect: 'wipe' }), item({ effect: 'wipe' }), triggered]
    window.slidesApi.getAnimations = vi.fn().mockResolvedValue(read)
    applyAnimation(ctx, 'wipe')
    expect(shape(sent()).slice(2)).toEqual([
      ['a', 'wipe', null, 'onClick'],
      ['b', 'wipe', null, 'withPrev'],
    ])
    await vi.waitFor(() => expect(ctx.setSelAnims).toHaveBeenCalledTimes(1))
    const late = vi.mocked(ctx.setSelAnims).mock.lastCall![0] as (sel: number[]) => number[]
    expect(late([])).toEqual([1, 2])
  })

  it('lets go of the shapes it was picked for, one or several; a replace in the pane has none to let go of', () => {
    for (const selectedIds of [['a', 'b'], ['a']]) {
      const ctx = context({ selectedIds })
      applyAnimation(ctx, 'wipe')
      expect(ctx.setSelectedIds).toHaveBeenCalledWith([])
    }
    const replaced = context({ animations: [item({})], selAnim: 0, selectedIds: [] })
    applyAnimation(replaced, 'wipe')
    expect(replaced.setSelectedIds).not.toHaveBeenCalled()
  })

  // PowerPoint for Mac: a path picked with rows selected and no shape replaces them where they are
  it('a path from the gallery replaces the selected effects with no shape selected, and is added and selected for a shape', async () => {
    const animations = [
      item({ sourceId: 'b' }),
      item({ effect: 'wipe', paragraph: 0, triggerId: 'pic', delayMs: 250 }),
      item({ effect: 'wipe', paragraph: 1, triggerId: 'pic', trigger: 'withPrev' }),
    ]
    const path = 'M 0 0 L 0 0.25 E'
    applyMotionPath(context({ animations, selAnims: [1], selectedIds: [] }), path)
    expect(
      sent().map((a) => [a.effect, a.motionPath ?? null, a.paragraph ?? null, a.triggerId ?? null]),
    ).toEqual([
      ['fade', null, null, null],
      ['motionPath', path, 0, 'pic'],
      ['motionPath', path, 1, 'pic'],
    ])
    expect(sent()[1]).toMatchObject({ delayMs: 250, durationMs: 2000 })
    setAnimations.mockClear()
    applyMotionPath(context({ animations, selAnims: [], selectedIds: [] }), path)
    expect(setAnimations).not.toHaveBeenCalled()

    const read = [...animations.slice(0, 1), item({ effect: 'motionPath' }), ...animations.slice(1)]
    window.slidesApi.getAnimations = vi.fn().mockResolvedValue(read)
    const added = context({ animations })
    applyMotionPath(added, path)
    expect(shape(sent()).at(-1)).toEqual(['a', 'motionPath', null, 'onClick'])
    expect(added.setSelectedIds).toHaveBeenCalledWith([])
    await vi.waitFor(() => expect(added.setSelAnims).toHaveBeenCalledTimes(1))
    const late = vi.mocked(added.setSelAnims).mock.lastCall![0] as (sel: number[]) => number[]
    expect(late([])).toEqual([1])
  })

  // PowerPoint for Mac: a drawn path is picked up like a gallery pick
  it('a path drawn for the selected object is added and selected, the object let go of', async () => {
    const animations = [item({ sourceId: 'b' }), item({ effect: 'wipe', triggerId: 'pic' })]
    const path = 'M 0.1 0.1 L 0.3 0.2'
    const read = [animations[0]!, item({ effect: 'motionPath' }), animations[1]!]
    window.slidesApi.getAnimations = vi.fn().mockResolvedValue(read)
    const ctx = context({ animations })
    expect(pathDrawTargets(ctx)).toEqual({ sourceIds: ['a'], rows: null })
    applyDrawnMotionPath(ctx, { a: path })
    expect(sent().at(-1)).toMatchObject({ sourceId: 'a', effect: 'motionPath', motionPath: path })
    expect(sent()).toHaveLength(3)
    expect(ctx.setSelectedIds).toHaveBeenCalledWith([])
    await vi.waitFor(() => expect(ctx.setSelAnims).toHaveBeenCalledTimes(1))
    const late = vi.mocked(ctx.setSelAnims).mock.lastCall![0] as (sel: number[]) => number[]
    expect(late([])).toEqual([1])
    // nothing selected at all: the tools are off
    expect(pathDrawTargets(context({ animations, selectedIds: [] }))).toBeNull()

    // several objects: one effect each, played together, every new row selected
    setAnimations.mockClear()
    const both = context({ animations, selectedIds: ['a', 'b'] })
    expect(pathDrawTargets(both)).toEqual({ sourceIds: ['a', 'b'], rows: null })
    window.slidesApi.getAnimations = vi
      .fn()
      .mockResolvedValue([animations[0]!, item({}), item({ sourceId: 'b' }), animations[1]!])
    applyDrawnMotionPath(both, { a: path, b: path })
    expect(
      sent()
        .slice(2)
        .map((a) => [a.sourceId, a.trigger, a.motionPath]),
    ).toEqual([
      ['a', 'onClick', path],
      ['b', 'withPrev', path],
    ])
    await vi.waitFor(() => expect(both.setSelAnims).toHaveBeenCalledTimes(1))
    expect(
      (vi.mocked(both.setSelAnims).mock.lastCall![0] as (sel: number[]) => number[])([]),
    ).toEqual([1, 2])
  })

  it('a path drawn with effects selected and no object replaces them where they are, each from its own object', () => {
    const animations = [
      item({ sourceId: 'b', delayMs: 250 }),
      item({ effect: 'spin' }),
      item({ effect: 'wipe', paragraph: 0, triggerId: 'pic' }),
      item({ effect: 'wipe', paragraph: 1, triggerId: 'pic', trigger: 'withPrev' }),
    ]
    const ctx = context({ animations, selAnims: [2, 0], selectedIds: [] })
    expect(pathDrawTargets(ctx)).toEqual({ sourceIds: ['a', 'b'], rows: [2, 0] })
    applyDrawnMotionPath(ctx, { a: 'M 0.1 0 L 0.2 0', b: 'M -0.1 0 L 0 0' })
    expect(
      sent().map((a) => [a.sourceId, a.effect, a.motionPath ?? null, a.paragraph ?? null]),
    ).toEqual([
      ['b', 'motionPath', 'M -0.1 0 L 0 0', null],
      ['a', 'spin', null, null],
      ['a', 'motionPath', 'M 0.1 0 L 0.2 0', 0],
      ['a', 'motionPath', 'M 0.1 0 L 0.2 0', 1],
    ])
    expect(sent()[0]).toMatchObject({ delayMs: 250 })
    expect(sent()[2]).toMatchObject({ triggerId: 'pic' })
    expect(ctx.setSelectedIds).not.toHaveBeenCalled()
    expect(ctx.setSelAnims).not.toHaveBeenCalled()
    // a shape selected on the slide is what the path is for, not the rows
    expect(pathDrawTargets(context({ animations, selAnims: [0], selectedIds: ['a'] }))).toEqual({
      sourceIds: ['a'],
      rows: null,
    })
  })

  it('Add Animation with no shape selected goes on the shapes of the selected rows, once each', () => {
    const animations = [item({ sourceId: 'b' }), item({}), item({ sourceId: 'b', effect: 'wipe' })]
    addAnimation(context({ animations, selAnims: [0, 2, 1], selectedIds: [] }), 'spin')
    expect(shape(sent()).slice(3)).toEqual([
      ['b', 'spin', null, 'onClick'],
      ['a', 'spin', null, 'withPrev'],
    ])
    setAnimations.mockClear()
    addAnimation(context({ animations, selAnims: [], selectedIds: [] }), 'spin')
    expect(setAnimations).not.toHaveBeenCalled()
  })

  it('the gallery shows the effect of the selected rows as on when no shape is selected and they agree', () => {
    const animations = [
      item({ effect: 'spin' }),
      item({ effect: 'wipe' }),
      item({ effect: 'wipe' }),
    ]
    expect(galleryEffectOf({ animations, selAnims: [1, 2] }, undefined)).toBe('wipe')
    expect(galleryEffectOf({ animations, selAnims: [0, 1] }, undefined)).toBeNull()
    expect(galleryEffectOf({ animations, selAnims: [] }, undefined)).toBeNull()
    expect(galleryEffectOf({ animations, selAnims: [1] }, 'a')).toBe('spin')
    // two directions of one gallery entry agree
    const wipes = [item({ effect: 'wipe' }), item({ effect: 'wipe', direction: 'top' })]
    expect(galleryEffectOf({ animations: wipes, selAnims: [0, 1] }, undefined)).toBe('wipe')
  })
})

// PowerPoint for Mac: a pick with a row of the Animation Pane selected changes that row only
describe('a gallery effect picked with an effect selected in the pane', () => {
  const animations = [
    item({ effect: 'flyIn', direction: 'left' }),
    item({ effect: 'spin', trigger: 'afterPrev', durationMs: 3000, delayMs: 250 }),
    item({ sourceId: 'b', effect: 'teeter' }),
    item({ effect: 'pulse', presetXml: '<p:par/>' }),
  ]

  it("replaces that effect in place: Start and delay stay, the length is the new effect's own", () => {
    const ctx = context({ animations, selAnim: 1, selectedIds: [] })
    applyAnimation(ctx, 'wipe')
    expect(sent().map((a) => [a.sourceId, a.effect, a.trigger, a.durationMs, a.delayMs])).toEqual([
      ['a', 'flyIn', 'onClick', 500, 0],
      ['a', 'wipe', 'afterPrev', 500, 250],
      ['b', 'teeter', 'onClick', 500, 0],
      ['a', 'pulse', 'onClick', 500, 0],
    ])
    expect(sent()[3]!.presetXml).toBe('<p:par/>')
    // the replaced row stays the selected one
    expect(ctx.setSelAnim).not.toHaveBeenCalled()
    expect(setAnimations).toHaveBeenCalledTimes(1)
  })

  it('drops what belonged to the old effect: its direction and the bytes kept from a file', () => {
    applyAnimation(context({ animations, selAnim: 0 }), 'fade')
    expect(sent()[0]).not.toHaveProperty('direction')
    setAnimations.mockClear()
    applyAnimation(context({ animations, selAnim: 3 }), 'fade')
    expect(sent()[3]).not.toHaveProperty('presetXml')
  })

  it('an effect laid out by paragraph keeps its paragraphs and their starts', () => {
    const built = [0, 1, 2].map((paragraph) =>
      item({ paragraph, trigger: paragraph ? 'withPrev' : 'onClick' }),
    )
    applyAnimation(context({ animations: [item({ sourceId: 'b' }), ...built], selAnim: 2 }), 'zoom')
    expect(shape(sent())).toEqual([
      ['b', 'fade', null, 'onClick'],
      ['a', 'zoom', 0, 'onClick'],
      ['a', 'zoom', 1, 'withPrev'],
      ['a', 'zoom', 2, 'withPrev'],
    ])
  })

  it('plays the replaced effect when AutoPreview is on', () => {
    const ctx = context({ animations, selAnim: 1, autoPreview: true })
    applyAnimation(ctx, 'wipe')
    expect(shape(ctx.setHoverAnim.mock.calls[0]![0].items)).toEqual([
      ['a', 'wipe', null, 'afterPrev'],
    ])
  })
})

// PowerPoint for Mac: rows picked with a click and Shift+click each become the new effect
describe('a gallery effect picked with several effects selected in the pane', () => {
  const animations = [
    item({ effect: 'teeter' }),
    item({ effect: 'spin', trigger: 'afterPrev', durationMs: 3000, delayMs: 250 }),
    item({ effect: 'flyIn', direction: 'left' }),
    item({ sourceId: 'b', effect: 'pulse', trigger: 'withPrev' }),
    item({ sourceId: 'b', effect: 'wipe' }),
  ]

  it('replaces each of them in place in one change, the rest of both shapes untouched', () => {
    const ctx = context({ animations, selAnims: [2, 3], selAnim: 3, selectedIds: [] })
    applyAnimation(ctx, 'grow')
    expect(setAnimations).toHaveBeenCalledTimes(1)
    expect(sent().map((a) => [a.sourceId, a.effect, a.trigger, a.durationMs, a.delayMs])).toEqual([
      ['a', 'teeter', 'onClick', 500, 0],
      ['a', 'spin', 'afterPrev', 3000, 250],
      ['a', 'grow', 'onClick', 2000, 0],
      ['b', 'grow', 'withPrev', 2000, 0],
      ['b', 'wipe', 'onClick', 500, 0],
    ])
    expect(sent()[2]).not.toHaveProperty('direction')
    // the replaced rows stay the selected ones
    expect(ctx.setSelAnim).not.toHaveBeenCalled()
    expect(ctx.setSelAnims).not.toHaveBeenCalled()
  })

  it('plays every replaced effect when AutoPreview is on, and skips a row that is gone', () => {
    const ctx = context({ animations, selAnims: [0, 4, 9], selAnim: 9, autoPreview: true })
    applyAnimation(ctx, 'fade')
    expect(shape(ctx.setHoverAnim.mock.calls[0]![0].items)).toEqual([
      ['a', 'fade', null, 'onClick'],
      ['b', 'fade', null, 'onClick'],
    ])
    expect(shape(sent()).map((a) => a[1])).toEqual(['fade', 'spin', 'flyIn', 'pulse', 'fade'])
  })

  it('Start, Duration and Delay go to every selected row; an option to the rows of that effect', () => {
    const page = [
      item({ effect: 'flyIn' }),
      item({ effect: 'spin' }),
      item({ sourceId: 'b', effect: 'flyIn', paragraph: 0 }),
      item({ sourceId: 'b', effect: 'flyIn', paragraph: 1 }),
    ]
    const ctx = () => context({ animations: page, selAnims: [1, 0, 2], selAnim: 2, timingIdx: 2 })
    patchAnimTiming(ctx(), { trigger: 'afterPrev', delayMs: 250 })
    expect(sent().map((a) => [a.trigger, a.delayMs])).toEqual([
      ['afterPrev', 250],
      ['afterPrev', 250],
      ['afterPrev', 250],
      ['onClick', 0],
    ])
    setAnimations.mockClear()
    patchAnimTiming(ctx(), { direction: 'left' })
    expect(sent().map((a) => a.direction ?? null)).toEqual(['left', null, 'left', 'left'])
  })

  it('Trigger goes to every selected row, and back to the slide order for the ones on a trigger', () => {
    const page = [
      item({ effect: 'flyIn' }),
      item({ effect: 'spin' }),
      item({ sourceId: 'b', effect: 'wipe' }),
      item({ sourceId: 'b', effect: 'pulse', triggerId: 'pic', triggerName: 'Picture' }),
    ]
    const ctx = context({ animations: page, selAnims: [0, 2], selAnim: 2, timingIdx: 2 })
    setAnimTrigger(ctx, 'pic')
    expect(sent().map((a) => a.triggerId ?? null)).toEqual(['pic', null, 'pic', 'pic'])
    expect(ctx.setSelAnim).toHaveBeenLastCalledWith(-1)
    // rows on different triggers show none as the current one, so a pick sets it rather than clears it
    expect(mixedAnimTiming({ animations: page, selAnims: [2, 3] }).triggerId).toBe(true)
    expect(mixedAnimTiming({ animations: page, selAnims: [0, 2] }).triggerId).toBe(false)
    setAnimations.mockClear()
    const mixed = context({ animations: page, selAnims: [2, 3], selAnim: 3, timingIdx: 3 })
    setAnimTrigger(mixed, 'pic')
    expect(sent().map((a) => a.triggerId ?? null)).toEqual([null, null, 'pic', 'pic'])
    setAnimations.mockClear()
    setAnimTrigger(context({ animations: page, selAnims: [3, 0], selAnim: 0, timingIdx: 0 }), null)
    expect(sent().map((a) => a.triggerId ?? null)).toEqual([null, null, null, null])
    setAnimations.mockClear()
    // the shape's last effect, shown with no row selected, is changed alone
    setAnimTrigger(context({ animations: page, selectedIds: ['a'], timingIdx: 1 }), 'pic')
    expect(sent().map((a) => a.triggerId ?? null)).toEqual([null, 'pic', null, 'pic'])
  })

  // PowerPoint for Mac: the effects moved to a trigger are still the selection
  it('Trigger keeps the selected rows selected where the list read back has them', async () => {
    const page = [
      item({ effect: 'flyIn' }),
      item({ effect: 'spin' }),
      item({ sourceId: 'b', effect: 'wipe' }),
      item({ sourceId: 'b', effect: 'pulse', triggerId: 'pic' }),
    ]
    const on = (effect: AnimationItem['effect']) => item({ effect, triggerId: 'pic' })
    window.slidesApi.getAnimations = vi
      .fn()
      .mockResolvedValue([page[1]!, on('flyIn'), on('wipe'), page[3]!])
    const ctx = context({ animations: page, selAnims: [0, 2], selAnim: 2, timingIdx: 2 })
    setAnimTrigger(ctx, 'pic')
    await vi.waitFor(() => expect(ctx.setSelAnims).toHaveBeenCalledTimes(1))
    const late = vi.mocked(ctx.setSelAnims).mock.lastCall![0] as (sel: number[]) => number[]
    expect(late([])).toEqual([1, 2])
    // a row picked in the pane meanwhile stays the selected one
    expect(late([3])).toEqual([3])

    window.slidesApi.getAnimations = vi
      .fn()
      .mockResolvedValue([page[0]!, page[1]!, page[2]!, item({ sourceId: 'b', effect: 'pulse' })])
    const back = context({ animations: page, selAnims: [3], selAnim: 3, timingIdx: 3 })
    setAnimTrigger(back, null)
    await vi.waitFor(() => expect(back.setSelAnims).toHaveBeenCalledTimes(1))
    expect(
      (vi.mocked(back.setSelAnims).mock.lastCall![0] as (s: number[]) => number[])([]),
    ).toEqual([3])

    // changed from the shape with no row selected: nothing becomes selected
    const shape = context({ animations: page, selectedIds: ['a'], timingIdx: 1 })
    setAnimTrigger(shape, 'pic')
    await Promise.resolve()
    await Promise.resolve()
    expect(shape.setSelAnims).not.toHaveBeenCalled()
  })

  it('the timing controls show a value only where the selected rows agree', () => {
    expect(mixedAnimTiming({ animations, selAnims: [0, 1] })).toMatchObject({
      trigger: true,
      durationMs: true,
      delayMs: true,
    })
    expect(mixedAnimTiming({ animations, selAnims: [0, 4] })).toMatchObject({
      trigger: false,
      durationMs: false,
      delayMs: false,
    })
    expect(mixedAnimTiming({ animations, selAnims: [1] }).trigger).toBe(false)
  })

  it('the timing controls show the last selected row the list still has, so they change the rows that are highlighted', () => {
    // row 9 was left behind by an undo: rows 0 and 4 are the ones still highlighted
    const sel = { animations, selAnims: [0, 4, 9] }
    expect(timingRowOf(sel, 'a')).toBe(4)
    expect(timingRowOf({ animations, selAnims: [9] }, 'a')).toBe(2)
    expect(timingRowOf({ animations, selAnims: [] }, undefined)).toBe(-1)
    patchAnimTiming(context({ ...sel, timingIdx: timingRowOf(sel, 'a') }), { delayMs: 250 })
    expect(sent().map((a) => a.delayMs)).toEqual([250, 250, 0, 0, 250])
  })

  it('a moved row takes the selection along', () => {
    const moved = context({ animations, selAnims: [3] })
    moveAnimation(moved, 1, 1)
    const swap = vi.mocked(moved.setSelAnims).mock.lastCall![0] as (sel: number[]) => number[]
    expect(swap([1, 3])).toEqual([2, 3])
    expect(swap([1, 2])).toEqual([2, 1])
  })

  // PowerPoint for Mac: the arrows move the selected rows as a block, and are off for rows apart
  it('selected rows next to each other move as a block, in their order, and stay selected', () => {
    const page = ['a', 'b', 'c', 'd', 'e'].map((sourceId) => item({ sourceId }))
    const order = () => sent().map((a) => a.sourceId)
    const up = context({ animations: page, selAnims: [3, 2] })
    moveAnimation(up, 2, -1)
    expect(order()).toEqual(['a', 'c', 'd', 'b', 'e'])
    const shift = vi.mocked(up.setSelAnims).mock.lastCall![0] as (sel: number[]) => number[]
    expect(shift([3, 2])).toEqual([2, 1])
    setAnimations.mockClear()
    moveAnimation(context({ animations: page, selAnims: [1, 2, 3] }), 3, 1)
    expect(order()).toEqual(['a', 'e', 'b', 'c', 'd'])
    setAnimations.mockClear()
    // a row outside the selection goes alone
    moveAnimation(context({ animations: page, selAnims: [1, 2] }), 4, -1)
    expect(order()).toEqual(['a', 'b', 'c', 'e', 'd'])
  })

  it('selected rows that are apart, at the end of the list, or next to the rows of a trigger do not move', () => {
    const page = [
      item({ sourceId: 'a' }),
      item({ sourceId: 'b' }),
      item({ sourceId: 'c' }),
      item({ sourceId: 'd', triggerId: 'pic' }),
    ]
    const rows = (selAnims: number[], idx: number, dir: -1 | 1) =>
      movableAnimRows({ animations: page, selAnims }, idx, dir)
    expect(rows([0, 2], 0, 1)).toEqual([])
    expect(rows([0, 2], 2, -1)).toEqual([])
    expect(rows([0, 1], 1, -1)).toEqual([])
    expect(rows([1, 2], 1, 1)).toEqual([])
    expect(rows([2, 3], 2, -1)).toEqual([])
    expect(rows([2, 1], 2, -1)).toEqual([1, 2])
    expect(rows([0, 2], 1, 1)).toEqual([1])
    moveAnimation(context({ animations: page, selAnims: [0, 2] }), 0, 1)
    expect(setAnimations).not.toHaveBeenCalled()
  })

  // PowerPoint for Mac: Delete in the pane takes the selected row, and the next one is selected
  it('Delete removes the selected rows alone and selects the row that moves up', () => {
    const kinds = () => sent().map((a) => a.effect)
    const before = animations.map((a) => a.effect)
    const one = context({ animations, selAnims: [1] })
    deleteAnimation(one, 1)
    expect(kinds()).toEqual(before.filter((_, i) => i !== 1))
    expect(one.setSelAnims).toHaveBeenLastCalledWith([1])
    setAnimations.mockClear()
    const several = context({ animations, selAnims: [3, 1] })
    deleteAnimation(several, 3)
    expect(kinds()).toEqual(before.filter((_, i) => i !== 1 && i !== 3))
    expect(several.setSelAnims).toHaveBeenLastCalledWith([1])
    setAnimations.mockClear()
    // a row outside the selection goes alone
    const other = context({ animations, selAnims: [1] })
    deleteAnimation(other, 0)
    expect(kinds()).toEqual(before.slice(1))
    setAnimations.mockClear()
    const last = context({ animations, selAnims: [animations.length - 1] })
    deleteAnimation(last, animations.length - 1)
    expect(last.setSelAnims).toHaveBeenLastCalledWith([animations.length - 2])
    setAnimations.mockClear()
    const only = context({ animations: animations.slice(0, 1), selAnims: [0] })
    deleteAnimation(only, 0)
    expect(sent()).toEqual([])
    expect(only.setSelAnims).toHaveBeenLastCalledWith([])
  })
})

// PowerPoint for Mac: Sequence goes to every selected effect, and the first of them stays selected
describe('Effect Options > Sequence with several effects selected', () => {
  it('lays out the effects of every selected row and keeps the first one selected', async () => {
    const animations = [
      item({ sourceId: 'b' }),
      item({ effect: 'wipe' }),
      item({ sourceId: 'pic' }),
      item({ sourceId: 'a2', effect: 'wipe' }),
    ]
    const ctx = context({ animations, selAnims: [3, 1], timingIdx: 1 })
    ;(ctx.slides[0] as { nodes: unknown[] }).nodes.push({
      sourceId: 'a2',
      type: 'text',
      text: { lines: [{ paraStart: true }, { paraStart: true }] },
    })
    setAnimSequence(ctx, 'byParagraph')
    expect(shape(sent())).toEqual([
      ['b', 'fade', null, 'onClick'],
      ['a', 'wipe', 0, 'onClick'],
      ['a', 'wipe', 1, 'onClick'],
      ['a', 'wipe', 2, 'onClick'],
      ['pic', 'fade', null, 'onClick'],
      ['a2', 'wipe', 0, 'onClick'],
      ['a2', 'wipe', 1, 'onClick'],
    ])
    // nothing is selected until the list is read back; a row picked meanwhile stays
    expect(ctx.setSelAnims).toHaveBeenLastCalledWith([])
    await vi.waitFor(() => expect(ctx.setSelAnims).toHaveBeenCalledTimes(2))
    const late = vi.mocked(ctx.setSelAnims).mock.lastCall![0] as (sel: number[]) => number[]
    expect(late([])).toEqual([1])
    expect(late([4])).toEqual([4])
  })

  it('with no row selected it changes the effect the controls show and selects nothing', () => {
    const ctx = context({ animations: [item({ sourceId: 'b' }), item({})], timingIdx: 1 })
    setAnimSequence(ctx, 'allAtOnce')
    expect(shape(sent()).map((a) => a[2])).toEqual([null, 0, 1, 2])
    expect(ctx.setSelAnims).toHaveBeenLastCalledWith([])
  })
})

describe('a click on a row of the Animation Pane', () => {
  it('selects that row alone, and keeps it when it is clicked again', () => {
    expect(pickAnimRows([], 2, {})).toEqual([2])
    expect(pickAnimRows([2], 2, {})).toEqual([2])
    expect(pickAnimRows([1, 2, 3], 2, {})).toEqual([2])
  })

  it('with Shift takes the rows from the first picked one, the clicked row last', () => {
    expect(pickAnimRows([2], 4, { range: true })).toEqual([2, 3, 4])
    expect(pickAnimRows([2, 3, 4], 0, { range: true })).toEqual([2, 1, 0])
    expect(pickAnimRows([], 3, { range: true })).toEqual([3])
  })

  it('with Cmd or Ctrl adds the row or drops it', () => {
    expect(pickAnimRows([0], 3, { toggle: true })).toEqual([0, 3])
    expect(pickAnimRows([0, 3, 1], 3, { toggle: true })).toEqual([0, 1])
  })
})

describe('AutoPreview', () => {
  it('plays an effect when it is applied, and keeps playing when the pointer leaves', () => {
    const ctx = context({ autoPreview: true })
    applyAnimation(ctx, 'flyIn')
    const shown = ctx.setHoverAnim.mock.calls[0]![0]
    expect(shown.applied).toBe(true)
    expect(shape(shown.items)).toEqual([['a', 'flyIn', null, 'onClick']])
  })

  it('plays nothing when it is off', () => {
    const ctx = context({ autoPreview: false })
    applyAnimation(ctx, 'flyIn')
    expect(ctx.setHoverAnim).not.toHaveBeenCalled()
  })

  it('has nothing to play when the animation is removed', () => {
    const ctx = context({ autoPreview: true, animations: [item({})], selAnims: [0] })
    deleteAnimation(ctx, 0)
    expect(ctx.setHoverAnim).not.toHaveBeenCalled()
    expect(sent()).toEqual([])
  })
})

// PowerPoint for Mac: an effect laid out by paragraph is one line of the pane until it is opened
describe('Animation Pane lines', () => {
  const para = (sourceId: string, paragraph?: number) =>
    item({ sourceId, effect: 'wipe', ...(paragraph === undefined ? {} : { paragraph }) })
  // as PowerPoint writes By Paragraph: the shape's own step, then one per paragraph
  const page = [
    item({ sourceId: 'x' }),
    para('a'),
    para('a', 0),
    para('a', 1),
    para('a', 2),
    item({ sourceId: 'y' }),
    para('b', 0),
    para('b', 1),
  ]
  const spans = (open: string[] = []) =>
    animPaneLines(page, new Set(open)).map((l) => [l.from, l.to])

  it('folds the steps of a by-paragraph effect into one line, with or without the step of the shape itself', () => {
    expect(spans()).toEqual([
      [0, 0],
      [1, 4],
      [5, 5],
      [6, 7],
    ])
    expect(animPaneLines(page, new Set()).map((l) => l.key)).toEqual([
      undefined,
      'a/wipe/0',
      undefined,
      'b/wipe/0',
    ])
  })

  it('an opened effect lists every step, the first one carrying the control', () => {
    expect(spans(['a/wipe/0'])).toEqual([
      [0, 0],
      [1, 1],
      [2, 2],
      [3, 3],
      [4, 4],
      [5, 5],
      [6, 7],
    ])
    expect(animPaneLines(page, new Set(['a/wipe/0']))[1]).toEqual({
      from: 1,
      to: 1,
      key: 'a/wipe/0',
      open: true,
    })
  })

  it('a second by-paragraph effect on the same shape folds on its own', () => {
    const twice = [para('a', 0), para('a', 1), para('a', 0), para('a', 1)]
    expect(animPaneLines(twice, new Set(['a/wipe/1'])).map((l) => [l.from, l.to, l.key])).toEqual([
      [0, 1, 'a/wipe/0'],
      [2, 2, 'a/wipe/1'],
      [3, 3, undefined],
    ])
  })

  it('a click on a folded line picks all its steps; Cmd adds or drops them, Shift reaches its far end', () => {
    const line = { from: 1, to: 4 }
    expect(pickAnimLine([0], line, {})).toEqual([1, 2, 3, 4])
    expect(pickAnimLine([0], line, { toggle: true })).toEqual([0, 1, 2, 3, 4])
    expect(pickAnimLine([0, 1, 2, 3, 4], line, { toggle: true })).toEqual([0])
    expect(pickAnimLine([0], line, { range: true })).toEqual([0, 1, 2, 3, 4])
    expect(pickAnimLine([5], line, { range: true })).toEqual([5, 4, 3, 2, 1])
    expect(pickAnimLine([0], { from: 5, to: 5 }, {})).toEqual([5])
  })

  it('a folded line moves with all its steps, and a line moving past it passes all of them', () => {
    const lines = animPaneLines(page, new Set())
    const lineOf = (row: number) => lines.find((l) => row >= l.from && row <= l.to)
    const order = () => sent().map((a) => `${a.sourceId}${a.paragraph ?? ''}`)
    const up = context({ animations: page, selAnims: [] })
    moveAnimation(up, 1, -1, lineOf)
    expect(order()).toEqual(['a', 'a0', 'a1', 'a2', 'x', 'y', 'b0', 'b1'])
    setAnimations.mockClear()
    const past = context({ animations: page, selAnims: [5] })
    moveAnimation(past, 5, -1, lineOf)
    expect(order()).toEqual(['x', 'y', 'a', 'a0', 'a1', 'a2', 'b0', 'b1'])
    const shift = vi.mocked(past.setSelAnims).mock.lastCall![0] as (sel: number[]) => number[]
    expect(shift([5])).toEqual([1])
    setAnimations.mockClear()
    moveAnimation(context({ animations: page, selAnims: [5] }), 5, 1, lineOf)
    expect(order()).toEqual(['x', 'a', 'a0', 'a1', 'a2', 'b0', 'b1', 'y'])
    expect(movableAnimRows({ animations: page, selAnims: [] }, 6, 1, lineOf)).toEqual([])
    expect(movableAnimRows({ animations: page, selAnims: [] }, 6, -1, lineOf)).toEqual([6, 7])
  })

  it('a folded line the selection holds one step of moves and is deleted whole', () => {
    const lines = animPaneLines(page, new Set())
    const lineOf = (row: number) => lines.find((l) => row >= l.from && row <= l.to)
    // as after Effect Options > By Paragraph: only the first step is selected
    const ctx = () => context({ animations: page, selAnims: [1] })
    expect(movableAnimRows(ctx(), 1, 1, lineOf)).toEqual([1, 2, 3, 4])
    moveAnimation(ctx(), 1, 1, lineOf)
    expect(sent().map((a) => `${a.sourceId}${a.paragraph ?? ''}`)).toEqual([
      'x',
      'y',
      'a',
      'a0',
      'a1',
      'a2',
      'b0',
      'b1',
    ])
    setAnimations.mockClear()
    // a row of the selection takes the folded line along, whole
    const both = context({ animations: page, selAnims: [0, 2] })
    expect(movableAnimRows(both, 0, 1, lineOf)).toEqual([0, 1, 2, 3, 4])
    deleteAnimation(ctx(), 1, lineOf)
    expect(sent().map((a) => a.sourceId)).toEqual(['x', 'y', 'b', 'b'])
  })

  it('Delete on a folded line that is not selected removes all its steps', () => {
    const lines = animPaneLines(page, new Set())
    deleteAnimation(context({ animations: page, selAnims: [] }), 1, (row) =>
      lines.find((l) => row >= l.from && row <= l.to),
    )
    expect(sent().map((a) => a.sourceId)).toEqual(['x', 'y', 'b', 'b'])
  })
})
