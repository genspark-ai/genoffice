import { describe, expect, it, vi } from 'vitest'
import { transitionVariantsOf as engineVariantsOf } from '@genoffice/pptx-engine'
import { buildSteps, computeNodeStates } from '../src/renderer/animation-play'
import { patchAnimTiming } from '../src/renderer/animation-actions'
import {
  RANDOM_POOL,
  TRANSITION_CATEGORY_LABEL,
  TRANSITION_DEFAULT_MS,
  TRANSITION_GALLERY,
  TRANSITION_KINDS,
  TRANSITION_LABEL,
  TRANSITION_VARIANT_LABEL,
  animDirectionOf,
  animDirectionsOf,
  transitionDurationMs,
  transitionPlay,
  transitionVariantsOf,
} from '../src/renderer/transition-options'
import { ribbonStrings } from '../src/renderer/i18n/strings-ribbon'
import type { ActionCtx } from '../src/renderer/action-context'
import type { AnimationItem, TransitionInfo } from '../src/shared/ipc'

const info = (patch: Partial<TransitionInfo>): TransitionInfo => ({
  kind: 'none',
  variant: null,
  durationMs: null,
  advanceOnClick: true,
  advanceMs: null,
  ...patch,
})

const item = (patch: Partial<AnimationItem>): AnimationItem => ({
  sourceId: 'a',
  targetName: 'a',
  effect: 'flyIn',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
  ...patch,
})

describe('transition Effect Options', () => {
  it('offers the choices the file format carries, in the same order', () => {
    for (const kind of TRANSITION_KINDS) {
      expect(transitionVariantsOf(kind)).toEqual(engineVariantsOf(kind))
    }
    expect(transitionVariantsOf('dissolve')).toEqual([])
    expect(transitionVariantsOf('none')).toEqual([])
  })

  it('has a label in every language for every transition, category and choice', () => {
    const keys = [
      ...Object.values(TRANSITION_LABEL),
      ...Object.values(TRANSITION_CATEGORY_LABEL),
      ...TRANSITION_KINDS.flatMap((k) => transitionVariantsOf(k)).map(
        (v) => TRANSITION_VARIANT_LABEL[v],
      ),
    ]
    for (const [lang, dict] of Object.entries(ribbonStrings)) {
      for (const key of keys) {
        expect((dict as Record<string, string>)[key], `${lang} ${key}`).toBeTruthy()
      }
    }
  })

  it("lists the gallery in PowerPoint's order, None first", () => {
    expect(TRANSITION_GALLERY.subtle.slice(0, 6)).toEqual([
      'none',
      'morph',
      'fade',
      'push',
      'wipe',
      'split',
    ])
    expect(TRANSITION_GALLERY.dynamic[0]).toBe('pan')
    expect(new Set(Object.values(TRANSITION_LABEL)).size).toBe(TRANSITION_KINDS.length)
  })

  it('plays the choice and duration of the slide for the effect it is set to', () => {
    expect(
      transitionPlay(info({ kind: 'push', variant: 'fromRight', durationMs: 1500 }), 0),
    ).toEqual({ kind: 'push', variant: 'fromRight', durationMs: 1500 })
    expect(transitionPlay(info({ kind: 'vortex' }), 0)).toEqual({
      kind: 'vortex',
      variant: null,
      durationMs: TRANSITION_DEFAULT_MS.vortex,
    })
    expect(transitionPlay(info({ kind: 'none' }), 0)).toBeNull()
    expect(transitionPlay(undefined, 0)).toBeNull()
  })

  it('a "random" slide plays some other kind with that kind\'s defaults, never Morph', () => {
    const slide = info({ kind: 'random', variant: 'fromLeft', durationMs: 900 })
    for (const pick of [0, 0.31, 0.5, 0.999, 1]) {
      const play = transitionPlay(slide, pick)!
      expect(RANDOM_POOL).toContain(play.kind)
      expect(play.variant).toBeNull()
      expect(play.durationMs).toBe(TRANSITION_DEFAULT_MS[play.kind])
    }
    expect(RANDOM_POOL).not.toContain('morph')
    expect(RANDOM_POOL).toHaveLength(TRANSITION_KINDS.length - 3)
  })

  it('shows the duration the show plays when the file sets none', () => {
    expect(transitionDurationMs('wipe', null)).toBe(600)
    expect(transitionDurationMs('wipe', 2000)).toBe(2000)
    expect(transitionDurationMs('none', null)).toBeNull()
    expect(transitionDurationMs('random', null)).toBeNull()
  })
})

describe('animation Effect Options', () => {
  it('offers a direction for the effects that have one', () => {
    // PowerPoint's Fly In menu: clockwise from the bottom
    const around = [
      'bottom',
      'bottomLeft',
      'left',
      'topLeft',
      'top',
      'topRight',
      'right',
      'bottomRight',
    ]
    expect(animDirectionsOf('flyIn')).toEqual(around)
    expect(animDirectionsOf('flyOut')).toEqual(around)
    expect(animDirectionsOf('wipe')).toEqual(['bottom', 'left', 'right', 'top'])
    expect(animDirectionsOf('wipeOut')).toEqual(['bottom', 'left', 'right', 'top'])
    expect(animDirectionsOf('fade')).toEqual([])
    expect(animDirectionsOf('spin')).toEqual([])
  })

  it('reads the side an animation plays from', () => {
    expect(animDirectionOf(item({}))).toBe('bottom')
    expect(animDirectionOf(item({ effect: 'wipeDown' }))).toBe('top')
    expect(animDirectionOf(item({ direction: 'left' }))).toBe('left')
  })

  it('flies in from the side the animation names', () => {
    const at = (direction: AnimationItem['direction']) => {
      const st = computeNodeStates(buildSteps([item({ direction })]), 0, 100, 540, 960).get('a')!
      return [Math.sign(st.dx), Math.sign(st.dy)]
    }
    expect(at('left')).toEqual([-1, 0])
    expect(at('right')).toEqual([1, 0])
    expect(at('top')).toEqual([0, -1])
    expect(at(undefined)).toEqual([0, 1])
    expect(at('topLeft')).toEqual([-1, -1])
    expect(at('bottomRight')).toEqual([1, 1])
    expect(at('topRight')).toEqual([1, -1])
    expect(at('bottomLeft')).toEqual([-1, 1])
  })

  it('flies out towards the side the animation names', () => {
    const st = computeNodeStates(
      buildSteps([item({ effect: 'flyOut', direction: 'right' })]),
      0,
      250,
      540,
      960,
    ).get('a')!
    expect(st.dx).toBeGreaterThan(0)
    expect(st.dy).toBe(0)
  })

  it('wipes in from the side the animation names', () => {
    const mode = (direction: AnimationItem['direction']) =>
      computeNodeStates(buildSteps([item({ effect: 'wipe', direction })]), 0, 250, 540, 960).get(
        'a',
      )!.clip?.mode
    expect(mode('left')).toBe('left')
    expect(mode('right')).toBe('right')
    expect(mode('top')).toBe('top')
    expect(mode(undefined)).toBe('btm')
  })

  it('gives a new direction to every paragraph step of the effect, and to nothing else', () => {
    const setAnimations = vi.fn().mockResolvedValue(true)
    ;(globalThis as { window: unknown }).window = {
      slidesApi: { setAnimations, getAnimations: vi.fn().mockResolvedValue([]) },
    }
    const animations = [
      item({ paragraph: 0 }),
      item({ paragraph: 1 }),
      item({ effect: 'wipe' }),
      item({ sourceId: 'b' }),
    ]
    patchAnimTiming(
      {
        animations,
        timingIdx: 1,
        selAnims: [],
        current: 0,
        setAnimations: vi.fn(),
        setDirty: vi.fn(),
      } as unknown as ActionCtx,
      { direction: 'left' },
    )
    const sent = setAnimations.mock.calls[0]![0].items as AnimationItem[]
    expect(sent.map((a) => a.direction ?? null)).toEqual(['left', 'left', null, null])
  })
})
