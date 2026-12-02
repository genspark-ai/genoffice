import { beforeEach, describe, expect, it, vi } from 'vitest'
import {
  addAnimation,
  animSequenceOf,
  applyAnimation,
  effectSteps,
  hoverPreviewAnimation,
  sequenceItems,
  setAnimSequence,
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
  const nodes: Record<string, unknown> = {
    a: { type: 'text', text: { lines: lines(3) } },
    b: { type: 'shape', text: { lines: lines(1) } },
    pic: { type: 'picture' },
  }
  const ctx = {
    animations: [],
    selectedIds: ['a'],
    timingIdx: -1,
    current: 0,
    animSequence: 'asOne',
    autoPreview: false,
    findNodeCtx: (id: string) => (nodes[id] ? { node: nodes[id] } : null),
    setAnimations: vi.fn(),
    setAnimSequence: vi.fn(),
    setDirty: vi.fn(),
    setSelAnim: vi.fn(),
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

  it('a second effect of the same kind on the shape is left alone when the first is laid out again', () => {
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
      ['a', null, 900],
    ])
  })

  it('two by-paragraph effects of the same kind fold back one at a time', () => {
    const animations = [
      ...sequenceItems(item({ durationMs: 700 }), 'byParagraph', 3),
      ...sequenceItems(item({ durationMs: 900 }), 'byParagraph', 3),
    ]
    setAnimSequence(context({ animations, timingIdx: 4 }), 'asOne')
    expect(sent().map((a) => [a.paragraph ?? null, a.durationMs])).toEqual([
      [0, 700],
      [1, 700],
      [2, 700],
      [null, 900],
    ])
  })

  it('a shape animated already takes a new effect in the Sequence its menu shows, not the last one picked elsewhere', () => {
    const animations = sequenceItems(item({}), 'byParagraph', 3)
    applyAnimation(context({ animations, animSequence: 'asOne' }), 'wipe')
    expect(shape(sent())).toEqual([
      ['a', 'wipe', 0, 'onClick'],
      ['a', 'wipe', 1, 'onClick'],
      ['a', 'wipe', 2, 'onClick'],
    ])
  })

  it('applies a new effect in the sequence chosen, to shapes with paragraphs to split', () => {
    applyAnimation(context({ selectedIds: ['a', 'b', 'pic'], animSequence: 'allAtOnce' }), 'fade')
    expect(shape(sent())).toEqual([
      ['a', 'fade', 0, 'onClick'],
      ['a', 'fade', 1, 'withPrev'],
      ['a', 'fade', 2, 'withPrev'],
      ['b', 'fade', null, 'onClick'],
      ['pic', 'fade', null, 'onClick'],
    ])
  })

  it('Add Animation follows the sequence too and keeps what is there', () => {
    addAnimation(
      context({ animations: [item({ sourceId: 'b' })], animSequence: 'byParagraph' }),
      'wipe',
    )
    expect(shape(sent())).toEqual([
      ['b', 'fade', null, 'onClick'],
      ['a', 'wipe', 0, 'onClick'],
      ['a', 'wipe', 1, 'onClick'],
      ['a', 'wipe', 2, 'onClick'],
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
      ['a', 'wipe', null, 'onClick'],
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

describe('AutoPreview', () => {
  it('plays an effect when it is applied, and keeps playing when the pointer leaves', () => {
    const ctx = context({ autoPreview: true })
    applyAnimation(ctx, 'flyIn')
    const shown = ctx.setHoverAnim.mock.calls[0]![0]
    expect(shown.applied).toBe(true)
    expect(shape(shown.items)).toEqual([['a', 'flyIn', null, 'onClick']])
  })

  it('plays nothing when it is off: not on apply, not on hover', () => {
    const ctx = context({ autoPreview: false })
    applyAnimation(ctx, 'flyIn')
    hoverPreviewAnimation(ctx, 'fade')
    expect(ctx.setHoverAnim).not.toHaveBeenCalled()
  })

  it('has nothing to play when the animation is removed', () => {
    const ctx = context({ autoPreview: true, animations: [item({})] })
    applyAnimation(ctx, 'none')
    expect(ctx.setHoverAnim).not.toHaveBeenCalled()
    expect(sent()).toEqual([])
  })
})
