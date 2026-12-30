import { beforeEach, describe, expect, it, vi } from 'vitest'
import { MOTION_PATH_PRESETS } from '@genoffice/pptx-engine/anim-presets'
import {
  MOTION_PATH_GALLERY,
  motionPathBox,
  motionPathFamilyEntry,
  motionPathLabel,
} from '../src/renderer/anim-gallery'
import { reverseAnimMotionPath, setAnimMotionPath } from '../src/renderer/animation-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import { animFrameAt } from '@genoffice/pptx-engine/anim-behaviors'
import { animProgramOf } from '../src/renderer/animation-play'
import { en } from '../src/renderer/i18n/ribbon/en'
import type { AnimationItem } from '../src/shared/ipc'

const name = (key: string) => en[key as keyof typeof en]
const families = MOTION_PATH_GALLERY.flatMap((s) => s.entries)
const family = (id: string) => families.find((f) => f.id === id)!
const pathItem = (id: number, patch: Partial<AnimationItem> = {}): AnimationItem => ({
  sourceId: 'a',
  targetName: 'a',
  effect: 'motionPath',
  trigger: 'onClick',
  durationMs: 2000,
  delayMs: 0,
  motionPath: families.flatMap((f) => f.variants).find((v) => v.id === id)!.path,
  pathPreset: id,
  ...patch,
})

describe('the Path Animation gallery', () => {
  it("lists PowerPoint for Mac's families under its two headings", () => {
    expect(
      MOTION_PATH_GALLERY.map((s) => [name(s.title), s.entries.map((f) => name(f.label))]),
    ).toEqual([
      ['Basic', ['Arcs', 'Lines', 'Loops', 'Shapes', 'Turns']],
      [
        'Complex',
        ['Bounce', 'Inverted Shape', 'Special Curve', 'Special Shape', 'Spiral', 'Star', 'Waves'],
      ],
    ])
  })

  it('a family applies its first path and offers the others in Effect Options under its heading', () => {
    const listed = (id: string) => {
      const f = family(id)
      return [name(f.heading), ...f.variants.map((v) => name(v.label))]
    }
    expect(listed('arcs')).toEqual(['Direction', 'Down', 'Left', 'Right', 'Up'])
    expect(listed('lines')).toEqual([
      'Direction',
      'Down',
      'Left',
      'Right',
      'Up',
      'Diagonal Down Right',
      'Diagonal Up Right',
    ])
    expect(listed('loops')).toEqual([
      'Loops',
      'Horizontal Figure 8',
      'Vertical Figure 8',
      'Loop de Loop',
    ])
    expect(listed('shapes')).toEqual([
      'Shapes',
      'Circle',
      'Curved Square',
      'Diamond',
      'Equal Triangle',
      'Hexagon',
      'Octagon',
      'Parallelogram',
      'Pentagon',
      'Right Triangle',
      'Square',
      'Trapezoid',
    ])
    expect(listed('turns')).toEqual([
      'Direction',
      'Turn Down',
      'Turn Down Right',
      'Turn Up',
      'Turn Up Right',
    ])
    expect(listed('bounce')).toEqual(['Direction', 'Left', 'Right'])
    expect(listed('invertedShape')).toEqual(['Shapes', 'Square', 'Triangle'])
    expect(listed('specialCurve')).toEqual([
      'Curves',
      'Figure 8 Four',
      'Funnel',
      'Heartbeat',
      'Spring',
      'Stairs Down',
    ])
    expect(listed('specialShape')).toEqual([
      'Shapes',
      'Bean',
      'Crescent Moon',
      'Curved X',
      'Curvy Star',
      'Football',
      'Heart',
      'Neutron',
      'Peanut',
      'Plus',
      'Pointy Star',
      'Swoosh',
      'Teardrop',
    ])
    expect(listed('spiral')).toEqual(['Direction', 'Left', 'Right'])
    expect(listed('star')).toEqual([
      'Points',
      '4 Point Star',
      '5 Point Star',
      '6 Point Star',
      '8 Point Star',
    ])
    expect(listed('waves')).toEqual([
      'Waves',
      'Curvy Left',
      'Curvy Right',
      'Decaying Wave',
      'S Curve 1',
      'S Curve 2',
      'Sine Wave',
      'Wave',
      'Zigzag',
    ])
  })

  it('knows the family of a preset effect; Buzz Saw and a path of its own have none', () => {
    expect(motionPathFamilyEntry(pathItem(45))?.id).toBe('specialCurve')
    expect(motionPathFamilyEntry(pathItem(45, { motionPath: 'M 0 0 L 0.4 0' }))).toBeUndefined()
    const saw = MOTION_PATH_PRESETS.find((p) => p.name === 'BuzzSaw')!
    const sawItem = { effect: 'motionPath' as const, motionPath: saw.path, pathPreset: saw.id }
    expect(motionPathFamilyEntry(sawItem)).toBeUndefined()
    expect(name(motionPathLabel(sawItem)!)).toBe('Buzz Saw')
  })

  it('names every preset in the Animation pane by its full name', () => {
    const names = MOTION_PATH_PRESETS.map((p) =>
      name(motionPathLabel({ effect: 'motionPath', motionPath: p.path, pathPreset: p.id })!),
    )
    expect(names.every(Boolean)).toBe(true)
    expect(new Set(names).size).toBe(64)
    expect(name(motionPathLabel(pathItem(37))!)).toBe('Arc Down')
  })

  it('names an effect by its preset only while its path is the preset path', () => {
    const item = pathItem(63)
    expect(motionPathLabel(item)).toBe('ribbonPathRight')
    expect(motionPathLabel({ ...item, motionPath: 'M 0 0 L 0.4 0' })).toBeUndefined()
    expect(motionPathLabel({ effect: 'motionPath', motionPath: item.motionPath })).toBeUndefined()
    expect(animProgramOf(item)?.accel).toBe(0.5)
    // without the preset's id the same path is a path of its own, played from its own node
    const own = animProgramOf({ effect: 'motionPath', motionPath: item.motionPath })
    expect(own).not.toBe(animProgramOf(item))
    expect(own?.behaviors).toMatchObject([{ type: 'motion', path: item.motionPath }])
  })

  it('boxes a path through relative segments', () => {
    expect(motionPathBox('M 0 0 L 0.25 0.1')).toEqual({ x: 0, y: 0, w: 0.25, h: 0.1 })
    const box = motionPathBox('M 0 0 l 0.1 0 l 0 0.1 l -0.3 0 Z')
    expect(box.x).toBeCloseTo(-0.2)
    expect(box.w).toBeCloseTo(0.3)
    expect(box.h).toBeCloseTo(0.1)
  })

  it('a path of its own with relative segments is followed from point to point', () => {
    const box = { x: 0.5, y: 0.5, w: 0.1, h: 0.1 }
    const end = (motionPath: string) =>
      animFrameAt(animProgramOf({ effect: 'motionPath', motionPath })!, Infinity, box)
    const straight = end('M 0 0 l 0.1 0 l 0 0.1 L 0.3 0.3')
    expect(straight.dx).toBeCloseTo(0.3)
    expect(straight.dy).toBeCloseTo(0.3)
    const curved = end('M 0 0 c 0.1 0 0.1 0.1 0.2 0.1 l 0.1 0')
    expect(curved.dx).toBeCloseTo(0.3)
    expect(curved.dy).toBeCloseTo(0.1)
    // halfway in time is halfway along: past the first run, half down the second
    const part = animFrameAt(
      animProgramOf({ effect: 'motionPath', motionPath: 'M 0 0 l 0.1 0 l 0 0.1 l 0.1 0' })!,
      1000,
      box,
    )
    expect(part.dx).toBeCloseTo(0.1)
    expect(part.dy).toBeCloseTo(0.05)
  })
})

describe('Effect Options on a path effect', () => {
  const setAnimations = vi.fn()
  beforeEach(() => {
    setAnimations.mockReset().mockResolvedValue(true)
    ;(globalThis as { window: unknown }).window = {
      slidesApi: { setAnimations, getAnimations: vi.fn().mockResolvedValue([]) },
    }
  })
  const context = (animations: AnimationItem[], timingIdx: number) =>
    ({
      animations,
      timingIdx,
      current: 0,
      autoPreview: false,
      setAnimations: vi.fn(),
      setDirty: vi.fn(),
      setHoverAnim: vi.fn(),
    }) as unknown as ActionCtx
  const sent = () =>
    (setAnimations.mock.calls[0]![0].items as AnimationItem[]).map((a) => [
      a.effect,
      a.motionPath ?? null,
      a.pathPreset ?? null,
    ])

  it('another path of the family replaces the effect in place as that preset', () => {
    const heartbeat = family('specialCurve').variants[2]!
    const fade: AnimationItem = { ...pathItem(28), effect: 'fade', motionPath: undefined }
    setAnimMotionPath(context([fade, pathItem(28, { presetXml: '<p:par/>' })], 1), heartbeat.path)
    expect(sent()).toEqual([
      ['fade', null, 28],
      ['motionPath', heartbeat.path, 45],
    ])
    expect(setAnimations.mock.calls[0]![0].items[1].presetXml).toBeUndefined()
  })

  it('does nothing for the path the effect has, or for an effect that is not a path', () => {
    setAnimMotionPath(context([pathItem(63)], 0), pathItem(63).motionPath!)
    setAnimMotionPath(context([{ ...pathItem(63), effect: 'fade' }], 0), 'M 0 0 L 0.1 0')
    reverseAnimMotionPath(context([{ ...pathItem(63), effect: 'fade', motionPath: undefined }], 0))
    expect(setAnimations).not.toHaveBeenCalled()
  })

  it('Reverse Path Direction makes it a path of its own; again, it is the preset once more', () => {
    reverseAnimMotionPath(context([pathItem(63)], 0))
    expect(sent()).toEqual([['motionPath', 'M 0.25 0 L 0 0', null]])
    setAnimations.mockClear()
    reverseAnimMotionPath(
      context([pathItem(63, { motionPath: 'M 0.25 0 L 0 0', pathPreset: undefined })], 0),
    )
    expect(sent()).toEqual([['motionPath', 'M 0 0 L 0.25 0', 63]])
  })
})
