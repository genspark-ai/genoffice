import { describe, expect, it } from 'vitest'
import {
  accentColors,
  BEVELS,
  effectItemLabel,
  pictureEffectSections,
  ROTATIONS,
  shapeEffectSections,
  textEffectSections,
  WARP_GROUPS,
  type EffectSection,
} from '../src/renderer/effect-presets'
import { drawsWarp } from '../src/renderer/text-warp'
import { strings } from '../src/renderer/i18n/strings'

const en = strings.en as Record<string, string>
const t = (key: string, vars?: Record<string, string | number>) =>
  (en[key] ?? `?${key}`).replace(/\{(\w+)\}/g, (_m, k: string) => String(vars?.[k] ?? `{${k}}`))
const accents = accentColors(null)
const names = (s: EffectSection) =>
  s.groups.flatMap((g) => g.items.map((i) => effectItemLabel(i, t as never)))
const section = (list: EffectSection[], id: EffectSection['id']) => list.find((s) => s.id === id)!

describe('Shape Effects', () => {
  const fx = shapeEffectSections(accents)

  it("has PowerPoint's seven categories in its order", () => {
    expect(fx.map((s) => t(s.title))).toEqual([
      'Preset',
      'Shadow',
      'Reflection',
      'Glow',
      'Soft Edges',
      'Bevel',
      '3-D Rotation',
    ])
  })

  it('Shadow lists Outer, Inner and Perspective under their names', () => {
    expect(names(section(fx, 'shadow'))).toEqual([
      'None',
      'Offset: Bottom Right',
      'Offset: Bottom',
      'Offset: Bottom Left',
      'Offset: Right',
      'Offset: Center',
      'Offset: Left',
      'Offset: Top Right',
      'Offset: Top',
      'Offset: Top Left',
      'Inside: Top Left',
      'Inside: Top',
      'Inside: Top Right',
      'Inside: Left',
      'Inside: Center',
      'Inside: Right',
      'Inside: Bottom Left',
      'Inside: Bottom',
      'Inside: Bottom Right',
      'Perspective: Upper Left',
      'Perspective: Upper Right',
      'Perspective: Below',
      'Perspective: Lower Left',
      'Perspective: Lower Right',
    ])
    const inner = section(fx, 'shadow').groups[2]!.items
    expect(inner.every((i) => i.effects.shadow?.inner)).toBe(true)
  })

  it('Reflection, Glow and Soft Edges carry the gallery counts', () => {
    expect(names(section(fx, 'reflection')).slice(0, 5)).toEqual([
      'None',
      'Tight Reflection: Touching',
      'Half Reflection: Touching',
      'Full Reflection: Touching',
      'Tight Reflection: 4 point offset',
    ])
    expect(names(section(fx, 'reflection'))).toHaveLength(10)
    const glow = section(fx, 'glow')
    expect(names(glow)).toHaveLength(25)
    expect(names(glow)[1]).toBe('Glow: 5 point; Accent color 1')
    expect(glow.groups[1]!.items[0]!.effects.glow).toEqual({
      color: '#4472C466',
      radius: 63500,
      scheme: 'accent1',
    })
    expect(names(section(fx, 'softEdges'))).toEqual([
      'None',
      '1 Point',
      '2.5 Point',
      '5 Point',
      '10 Point',
      '25 Point',
      '50 Point',
    ])
  })

  it('Preset has twelve, Bevel twelve types and 3-D Rotation twenty-five cameras', () => {
    expect(names(section(fx, 'preset'))).toEqual([
      'None',
      ...Array.from({ length: 12 }, (_, i) => `Preset ${i + 1}`),
    ])
    expect(BEVELS.map(([, label]) => t(label))).toEqual([
      'Circle',
      'Relaxed Inset',
      'Cross',
      'Cool Slant',
      'Angle',
      'Soft Round',
      'Convex',
      'Slope',
      'Divot',
      'Riblet',
      'Hard Edge',
      'Art Deco',
    ])
    expect(new Set(BEVELS.map(([prst]) => prst)).size).toBe(12)
    expect(ROTATIONS.map((g) => [t(g.title), g.cameras.length])).toEqual([
      ['Parallel', 10],
      ['Perspective', 11],
      ['Oblique', 4],
    ])
    expect(names(section(fx, 'rotation'))).toContain('Perspective Heroic Extreme Right')
  })

  it('every pick that removes an effect says so with null, and every category has one', () => {
    for (const s of fx) {
      const none = s.groups[0]!.items[0]!
      expect(Object.values(none.effects).every((v) => v === null)).toBe(true)
    }
    expect(section(fx, 'rotation').groups[0]!.items[0]!.effects).toEqual({ camera: null })
  })

  it('no string is missing', () => {
    for (const s of [...fx, ...textEffectSections(accents)]) {
      expect(
        [t(s.title), ...names(s), ...(s.options ? [t(s.options.label)] : [])].join(),
      ).not.toMatch(/\?|\{/)
    }
  })
})

describe('Picture Effects and Text Effects', () => {
  it('a picture gets the categories the canvas draws on it', () => {
    expect(pictureEffectSections(accents).map((s) => s.id)).toEqual([
      'shadow',
      'reflection',
      'glow',
      'softEdges',
    ])
  })

  it("Text Effects has PowerPoint's six categories, and only transforms the canvas draws", () => {
    expect(textEffectSections(accents).map((s) => t(s.title))).toEqual([
      'Shadow',
      'Reflection',
      'Glow',
      'Bevel',
      '3-D Rotation',
      'Transform',
    ])
    const warps = WARP_GROUPS.flatMap((g) => g.warps.map(([prst]) => prst))
    expect(warps.filter((p) => !drawsWarp(p))).toEqual([])
    expect(new Set(warps).size).toBe(warps.length)
    // under Warp the four path names stand for the filled kinds
    expect(WARP_GROUPS[1]!.warps.slice(8, 12).map(([prst]) => prst)).toEqual([
      'textArchUpPour',
      'textArchDownPour',
      'textCirclePour',
      'textButtonPour',
    ])
    expect(WARP_GROUPS.map((g) => [t(g.title), ...g.warps.map(([, label]) => t(label))])).toEqual([
      ['Follow Path', 'Arch Up', 'Arch Down', 'Circle', 'Button'],
      [
        'Warp',
        'Square',
        'Stop',
        'Triangle Up',
        'Triangle Down',
        'Chevron Up',
        'Chevron Down',
        'Ring Inside',
        'Ring Outside',
        'Arch Up',
        'Arch Down',
        'Circle',
        'Button',
        'Curve Up',
        'Curve Down',
        'Can Up',
        'Can Down',
        'Wave 1',
        'Wave 2',
        'Double Wave 1',
        'Double Wave 2',
        'Inflate',
        'Deflate',
        'Inflate Bottom',
        'Deflate Bottom',
        'Inflate Top',
        'Deflate Top',
        'Deflate Inflate',
        'Deflate Inflate Deflate',
        'Fade Right',
        'Fade Left',
        'Fade Up',
        'Fade Down',
        'Slant Up',
        'Slant Down',
        'Cascade Up',
        'Cascade Down',
      ],
    ])
  })
})
