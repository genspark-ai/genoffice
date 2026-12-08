/** Effect Options above Sequence: the lists PowerPoint for Mac shows, and what a pick writes. */
import { beforeEach, describe, expect, it, vi } from 'vitest'
import { animFrameAt } from '@genoffice/pptx-engine/anim-behaviors'
import { animGalleryKindOf, animOptionGroups } from '../src/renderer/anim-effect-options'
import { applyAnimation, patchAnimTiming } from '../src/renderer/animation-actions'
import { animProgramOf, buildSteps, computeNodeStates } from '../src/renderer/animation-play'
import { en as ribbon } from '../src/renderer/i18n/ribbon/en'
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

const en: Record<string, string> = ribbon

/** "Title: choice, choice*, …" per list, the starred choice checked */
const menu = (patch: Partial<AnimationItem>): string =>
  animOptionGroups(item(patch))
    .map(
      (g) =>
        `${en[g.title]}: ` +
        g.rows.map((r) => (r.label ? en[r.label] : r.text) + (r.active ? '*' : '')).join(', '),
    )
    .join(' ; ')

const BARS = 'Direction: Horizontal*, Vertical'
const SPOKES = 'Spokes: 1 Spoke*, 2 Spokes, 3 Spokes, 4 Spokes, 8 Spokes'
const SPLIT = 'Direction: Horizontal In, Horizontal Out, Vertical In*, Vertical Out'
const STRIPS = 'Direction: Left Down*, Left Up, Right Down, Right Up'
const SHAPES = 'Shapes: Circle*, Box, Diamond, Plus'
const FROM4 = 'Direction: From Bottom*, From Left, From Right, From Top'
const TO4 = 'Direction: To Bottom*, To Left, To Right, To Top'

describe('Effect Options lists', () => {
  it.each([
    ['blinds', BARS],
    ['blindsOut', BARS],
    ['randomBars', BARS],
    ['randomBarsOut', BARS],
    ['basicSwivel', BARS],
    ['basicSwivelOut', BARS],
    ['checkerboard', 'Direction: Across*, Down'],
    ['checkerboardOut', 'Direction: Across*, Up'],
    ['peekIn', FROM4],
    ['peekOut', TO4],
    ['wipe', FROM4],
    ['wipeOut', FROM4],
    ['shapeIn', `Direction: In*, Out ; ${SHAPES}`],
    ['shapeOut', `Direction: In, Out* ; ${SHAPES}`],
    ['splitIn', SPLIT],
    ['splitOut', SPLIT],
    ['strips', STRIPS],
    ['stripsOut', STRIPS],
    ['wheel', SPOKES],
    ['wheelOut', SPOKES],
    ['stretch', 'Direction: Across*, From Bottom, From Left, From Right, From Top'],
    ['collapse', 'Direction: Across*, To Bottom, To Left, To Right, To Top'],
    [
      'zoom',
      'Zoom: In*, In From Screen Center, In Slightly, Out, Out From Screen Bottom, Out Slightly',
    ],
    [
      'zoomOut',
      'Zoom: Out*, Out To Screen Center, Out Slightly, In, In To Screen Bottom, In Slightly',
    ],
    ['fadedZoom', 'Vanishing Point: Object Center*, Slide Center'],
    ['fadedZoomOut', 'Vanishing Point: Object Center*, Slide Center'],
    ['ascend', 'Direction: Float Up*, Float Down'],
    ['ascendOut', 'Direction: Float Up, Float Down*'],
    ['grow', 'Direction: Horizontal, Vertical, Both* ; Amount: Tiny, Smaller, Larger*, Huge'],
    [
      'spin',
      'Direction: Clockwise*, Counterclockwise ; Amount: Quarter Spin, Half Spin, Full Spin*, Two Spins',
    ],
    ['transparency', 'Amount: 25%, 50%*, 75%, 100%'],
    [
      'flyIn',
      'Direction: From Bottom*, From Bottom-Left, From Left, From Top-Left, From Top, From Top-Right, From Right, From Bottom-Right',
    ],
    [
      'flyOut',
      'Direction: To Bottom*, To Bottom-Left, To Left, To Top-Left, To Top, To Top-Right, To Right, To Bottom-Right',
    ],
    ['fade', ''],
    ['wedge', ''],
    ['teeter', ''],
  ] as const)('%s', (effect, lists) => {
    expect(menu({ effect })).toBe(lists)
  })

  it('checks the choice the effect is on', () => {
    expect(menu({ effect: 'blinds', variant: 'vertical' })).toBe('Direction: Horizontal, Vertical*')
    expect(menu({ effect: 'shapeIn', variant: 'out+box' })).toBe(
      'Direction: In, Out* ; Shapes: Circle, Box*, Diamond, Plus',
    )
    expect(menu({ effect: 'descend' })).toBe('Direction: Float Up, Float Down*')
    expect(menu({ effect: 'descendOut' })).toBe('Direction: Float Up*, Float Down')
    expect(menu({ effect: 'peekOut', variant: 'left' })).toBe(
      'Direction: To Bottom, To Left*, To Right, To Top',
    )
    expect(menu({ effect: 'transparency', variant: '75' })).toBe('Amount: 25%, 50%, 75%*, 100%')
  })

  it('a direction that is a preset of its own shows as its gallery entry', () => {
    expect(animGalleryKindOf('descend')).toBe('ascend')
    expect(animGalleryKindOf('descendOut')).toBe('ascendOut')
    expect(animGalleryKindOf('wipeDown')).toBe('wipe')
    expect(animGalleryKindOf('spin')).toBe('spin')
  })
})

const setAnimations = vi.fn()
beforeEach(() => {
  setAnimations.mockReset().mockResolvedValue(true)
  ;(globalThis as { window: unknown }).window = {
    slidesApi: { setAnimations, getAnimations: vi.fn().mockResolvedValue([]) },
  }
})

function context(patch: Partial<ActionCtx>) {
  return {
    animations: [],
    selectedIds: ['a'],
    timingIdx: 0,
    selAnim: -1,
    current: 0,
    animSequence: 'asOne',
    autoPreview: false,
    slides: [{ nodes: [{ sourceId: 'a', type: 'shape' }] }],
    setAnimations: vi.fn(),
    setAnimSequence: vi.fn(),
    setDirty: vi.fn(),
    setSelAnim: vi.fn(),
    setSelAnims: vi.fn(),
    selAnims: (patch.selAnim ?? -1) >= 0 ? [patch.selAnim!] : [],
    setStatus: vi.fn(),
    setHoverAnim: vi.fn(),
    ...patch,
  } as unknown as ActionCtx
}
const sent = () => setAnimations.mock.calls.at(-1)![0].items as AnimationItem[]
const pick = (a: AnimationItem, list: string, row: string) =>
  animOptionGroups(a)
    .find((g) => g.id === list)!
    .rows.find((r) => r.id === row)!.patch

describe('picking an Effect Option', () => {
  it('writes the choice, keeps the other list, and drops what the file wrote', () => {
    const shape = item({ effect: 'shapeIn', variant: 'box', presetXml: '<p:par/>' })
    patchAnimTiming(context({ animations: [shape] }), pick(shape, 'direction', 'out'))
    expect(sent()[0]).toMatchObject({ effect: 'shapeIn', variant: 'out+box' })
    expect(sent()[0]).not.toHaveProperty('presetXml')
  })

  it('back on every default the effect carries no variant', () => {
    const spin = item({ effect: 'spin', variant: 'counterclockwise', durationMs: 2000 })
    patchAnimTiming(context({ animations: [spin] }), pick(spin, 'direction', 'clockwise'))
    expect(sent()[0]).not.toHaveProperty('variant')
    expect(sent()[0]).toMatchObject({ effect: 'spin', durationMs: 2000 })
  })

  it("goes to every paragraph step of the effect, not to the shape's other effects", () => {
    const page = [
      item({ effect: 'wheel', paragraph: 0 }),
      item({ effect: 'wheel', paragraph: 1, trigger: 'withPrev' }),
      item({ effect: 'blinds' }),
      // a second Wheel on the shape is an effect of its own
      item({ effect: 'wheel', triggerId: 'pic' }),
    ]
    patchAnimTiming(context({ animations: page, timingIdx: 1 }), pick(page[1]!, 'spokes', '4'))
    expect(sent().map((a) => a.variant ?? null)).toEqual(['4', '4', null, null])
  })

  it('Float Down is the other preset; Start, Duration and Delay stay', () => {
    const float = item({ effect: 'ascend', trigger: 'afterPrev', durationMs: 1500, delayMs: 250 })
    patchAnimTiming(context({ animations: [float] }), pick(float, 'direction', 'floatDown'))
    const { targetName: _name, ...wire } = float
    expect(sent()[0]).toEqual({ ...wire, effect: 'descend' })
  })

  it('a length change keeps the option; another effect picked in its place starts on its defaults', () => {
    const blinds = item({ effect: 'blinds', variant: 'vertical' })
    patchAnimTiming(context({ animations: [blinds] }), { durationMs: 2000 })
    expect(sent()[0]).toMatchObject({ variant: 'vertical', durationMs: 2000 })
    applyAnimation(context({ animations: [blinds], selAnim: 0 }), 'randomBars')
    expect(sent()[0]).toMatchObject({ effect: 'randomBars' })
    expect(sent()[0]).not.toHaveProperty('variant')
  })
})

describe('playing an Effect Option', () => {
  const box = { x: 0.2, y: 0.2, w: 0.3, h: 0.2 }
  const frame = (patch: Partial<AnimationItem>, at = 0.5) => {
    const program = animProgramOf(item(patch))!
    return animFrameAt(program, program.durMs * at, box)
  }

  it('reveals with the filter of the choice', () => {
    expect(frame({ effect: 'blinds', variant: 'vertical' }).masks[0]!.filter).toBe(
      'blinds(vertical)',
    )
    expect(frame({ effect: 'wheel', variant: '8' }).masks[0]!.filter).toBe('wheel(8)')
    expect(frame({ effect: 'shapeIn', variant: 'out+diamond' }).masks[0]!.filter).toBe(
      'diamond(out)',
    )
    expect(frame({ effect: 'splitIn', variant: 'horizontalOut' }).masks[0]!.filter).toBe(
      'barn(outHorizontal)',
    )
  })

  it('a hand-drawn exit Wipe clears from the side it is named for', () => {
    const wipeOut = item({ effect: 'wipeOut', direction: 'left' })
    const states = computeNodeStates(buildSteps([wipeOut]), 0, 250, 540, 960)
    expect(states.get('a')!.clip?.mode).toBe('right')
  })
})
