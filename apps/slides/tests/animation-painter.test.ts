import { beforeEach, describe, expect, it, vi } from 'vitest'
import {
  applyAnimPainter,
  paintAnimations,
  toggleAnimPainter,
} from '../src/renderer/animation-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import type { AnimationItem } from '../src/shared/ipc'

const item = (sourceId: string, effect: string, paragraph?: number): AnimationItem =>
  ({
    sourceId,
    targetName: sourceId,
    effect,
    trigger: 'onClick',
    durationMs: 500,
    delayMs: 0,
    ...(paragraph === undefined ? {} : { paragraph }),
  }) as AnimationItem

describe('Animation Painter', () => {
  const setAnimations = vi.fn()
  const getAnimations = vi.fn(async () => [])
  beforeEach(() => {
    vi.clearAllMocks()
    ;(globalThis as { window: unknown }).window = {
      slidesApi: { setAnimations: setAnimations.mockResolvedValue(true), getAnimations },
    }
  })

  it("replaces the target's animations with the picked-up ones, at the end of the page list", () => {
    const page = [item('a', 'fade'), item('b', 'wipe'), item('c', 'spin'), item('a', 'pulse')]
    const picked = page.filter((a) => a.sourceId === 'a')
    expect(paintAnimations(page, picked, 'b', 0).map((a) => [a.sourceId, a.effect])).toEqual([
      ['a', 'fade'],
      ['c', 'spin'],
      ['a', 'pulse'],
      ['b', 'fade'],
      ['b', 'pulse'],
    ])
  })

  it('keeps by-paragraph steps when the target has the paragraphs, else takes each effect once', () => {
    const picked = [item('a', 'fade', 0), item('a', 'fade', 1), item('a', 'fade', 2)]
    expect(paintAnimations([], picked, 'b', 3).map((a) => a.paragraph)).toEqual([0, 1, 2])
    const whole = paintAnimations([], picked, 'b', 1)
    expect(whole).toHaveLength(1)
    expect(whole[0]).not.toHaveProperty('paragraph')
  })

  const makeCtx = (over: Record<string, unknown>): ActionCtx =>
    ({
      current: 0,
      animations: [],
      animPainter: null,
      selectedIds: [],
      setAnimPainter: vi.fn(),
      setAnimations: vi.fn(),
      setSelAnim: vi.fn(),
      setStatus: vi.fn(),
      setDirty: vi.fn(),
      findNodeCtx: () => null,
      ...over,
    }) as unknown as ActionCtx

  it('picks up from one object that has animations, and is put down by a second press', () => {
    const animations = [item('a', 'fade'), item('b', 'wipe')]
    const none = makeCtx({ animations, selectedIds: ['c'] })
    toggleAnimPainter(none)
    expect(none.setAnimPainter).not.toHaveBeenCalled()

    const one = makeCtx({ animations, selectedIds: ['a'] })
    toggleAnimPainter(one)
    expect(one.setAnimPainter).toHaveBeenCalledWith([animations[0]])

    const armed = makeCtx({ animations, animPainter: [animations[0]] })
    toggleAnimPainter(armed)
    expect(armed.setAnimPainter).toHaveBeenCalledWith(null)
  })

  it('paints the clicked object once, in one write of the page list', async () => {
    const animations = [item('a', 'fade'), item('b', 'wipe')]
    const ctx = makeCtx({ animations, animPainter: [animations[0]] })
    applyAnimPainter(ctx, 'b')
    expect(ctx.setAnimPainter).toHaveBeenCalledWith(null)
    expect(setAnimations).toHaveBeenCalledTimes(1)
    expect(
      setAnimations.mock.calls[0]![0].items.map((a: AnimationItem) => [a.sourceId, a.effect]),
    ).toEqual([
      ['a', 'fade'],
      ['b', 'fade'],
    ])
  })

  it('clicked on the object it was picked up from, is put down: nothing written, the tip cleared', () => {
    const picked = [item('a', 'fade')]
    // the page list has been read again since the pick-up: equal items, other objects
    const ctx = makeCtx({ animations: [item('a', 'fade'), item('b', 'wipe')], animPainter: picked })
    applyAnimPainter(ctx, 'a')
    expect(ctx.setAnimPainter).toHaveBeenCalledWith(null)
    expect(ctx.setStatus).toHaveBeenCalledWith('')
    expect(setAnimations).not.toHaveBeenCalled()
  })

  it('still paints an object on another slide that happens to share the id', () => {
    const ctx = makeCtx({ animations: [item('a', 'wipe')], animPainter: [item('a', 'fade')] })
    applyAnimPainter(ctx, 'a')
    expect(setAnimations).toHaveBeenCalledTimes(1)
  })
})
