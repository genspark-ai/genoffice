/**
 * Shape Effects, Picture Effects and Text Effects: what each gallery pick writes.
 * Document data, so the values stay literal and never follow the UI theme.
 */
import type { SetEffectsPatch } from '../shared/ipc'
import type { StringKey } from './i18n/locale'

const pt = (v: number) => Math.round(v * 12700)

/** One gallery preset: the full shadow the tile applies, as PowerPoint writes it. */
export interface ShadowPresetDef {
  inner?: boolean
  dirDeg: number
  dist: number
  blurRad: number
  sx?: number
  sy?: number
  kxDeg?: number
  algn?: string
  /** Preset color (the alpha byte is the preset's transparency; RGB keeps the user's pick) */
  color: string
}

// an offset shadow is anchored at the corner it falls away from; Top alone states no anchor
const OUTER = (dirDeg: number, algn?: string): ShadowPresetDef => ({
  dirDeg,
  dist: 38100,
  blurRad: 50800,
  ...(algn ? { algn } : {}),
  color: '#00000066',
})
// an inside shadow is named for the edge it lies along, and its direction points at that edge
const INNER = (dirDeg: number): ShadowPresetDef => ({
  inner: true,
  dirDeg,
  dist: 50800,
  blurRad: 63500,
  color: '#00000080',
})
const PERSPECTIVE = (
  dirDeg: number,
  dist: number,
  sy: number,
  kxDeg: number,
  algn: string,
): ShadowPresetDef => ({ dirDeg, dist, blurRad: 76200, sy, kxDeg, algn, color: '#00000033' })

export const SHADOW_PRESETS: Record<string, ShadowPresetDef> = {
  r: OUTER(0, 'l'),
  br: OUTER(45, 'tl'),
  b: OUTER(90, 't'),
  bl: OUTER(135, 'tr'),
  l: OUTER(180, 'r'),
  tl: OUTER(225, 'br'),
  t: OUTER(270),
  tr: OUTER(315, 'bl'),
  center: {
    dirDeg: 0,
    dist: 0,
    blurRad: 63500,
    sx: 1.02,
    sy: 1.02,
    algn: 'ctr',
    color: '#00000066',
  },
  'in-tl': INNER(225),
  'in-t': INNER(270),
  'in-tr': INNER(315),
  'in-l': INNER(180),
  'in-center': { inner: true, dirDeg: 0, dist: 0, blurRad: 114300, color: '#000000' },
  'in-r': INNER(0),
  'in-bl': INNER(135),
  'in-b': INNER(90),
  'in-br': INNER(45),
  // the upper pair stands the silhouette up behind the shape, the lower pair lays it
  // flipped on the ground in front; Below is a detached flat bar
  'p-ul': PERSPECTIVE(225, 0, 0.23, 20, 'br'),
  'p-ur': PERSPECTIVE(315, 0, 0.23, -20, 'bl'),
  'p-b': { dirDeg: 90, dist: 317500, blurRad: 152400, sx: 0.9, sy: -0.19, color: '#00000026' },
  'p-ll': PERSPECTIVE(135, 12700, -0.23, 13.34, 'br'),
  'p-lr': PERSPECTIVE(45, 12700, -0.23, -13.34, 'bl'),
}

const near = (a: number, b: number, tol: number) => Math.abs(a - b) <= tol
const sameAngle = (a: number, b: number) => near((((a - b) % 360) + 540) % 360, 180, 1)

/**
 * The gallery preset a shadow is, by its values: 'none' for no shadow, '' for one that is
 * no preset (a custom shadow, or the numbers an older build of this app wrote).
 */
export function shadowPresetKey(s: Omit<ShadowPresetDef, 'color'> | null | undefined): string {
  if (!s) return 'none'
  const hit = Object.entries(SHADOW_PRESETS).find(([, p]) => {
    const offset = p.dist > 0 || !!p.kxDeg
    return (
      !!p.inner === !!s.inner &&
      near(s.blurRad, p.blurRad, 700) &&
      near(s.dist, p.dist, 700) &&
      (!offset || sameAngle(s.dirDeg, p.dirDeg)) &&
      near(s.sx ?? 1, p.sx ?? 1, 0.005) &&
      near(s.sy ?? 1, p.sy ?? 1, 0.005) &&
      near(s.kxDeg ?? 0, p.kxDeg ?? 0, 0.1)
    )
  })
  return hit?.[0] ?? ''
}

/** PPT gallery orders (3×3 grids; perspective is a 3+2 row). */
export const SHADOW_GAL_OUTER = ['br', 'b', 'bl', 'r', 'center', 'l', 'tr', 't', 'tl'] as const
export const SHADOW_GAL_INNER = [
  'in-tl',
  'in-t',
  'in-tr',
  'in-l',
  'in-center',
  'in-r',
  'in-bl',
  'in-b',
  'in-br',
] as const
export const SHADOW_GAL_PERSP = ['p-ul', 'p-ur', 'p-b', 'p-ll', 'p-lr'] as const

/** One pick of a gallery: shape and picture picks never carry `warp` */
export type EffectPick = SetEffectsPatch & { warp?: { prst: string } | null }

export interface EffectItem {
  key: string
  label: StringKey
  /** a direction name filled into the label's {dir} */
  dir?: StringKey
  vars?: Record<string, string | number>
  /** a second part after a colon, as in "Half Reflection: 4 point offset" */
  suffix?: { key: StringKey; vars?: Record<string, string | number> }
  effects: EffectPick
}

export interface EffectGroup {
  title?: StringKey
  /** gallery columns, as PowerPoint lays the group out */
  cols?: number
  items: EffectItem[]
}

export type EffectPaneSection =
  'shadow' | 'reflection' | 'glow' | 'softEdges' | 'bevel' | 'rotation'

export interface EffectSection {
  id: 'preset' | 'shadow' | 'reflection' | 'glow' | 'softEdges' | 'bevel' | 'rotation' | 'transform'
  title: StringKey
  groups: EffectGroup[]
  /** the "… Options…" row at the foot, and the format pane section it opens */
  options?: { label: StringKey; pane: EffectPaneSection }
}

const DIR_LABEL: Record<string, StringKey> = {
  r: 'paneEffDirR',
  br: 'paneEffDirBR',
  b: 'paneEffDirB',
  bl: 'paneEffDirBL',
  l: 'paneEffDirL',
  tl: 'paneEffDirTL',
  t: 'paneEffDirT',
  tr: 'paneEffDirTR',
  center: 'paneEffCenter',
  'p-ul': 'ribbonFxUpperLeft',
  'p-ur': 'ribbonFxUpperRight',
  'p-b': 'ribbonFxBelow',
  'p-ll': 'ribbonFxLowerLeft',
  'p-lr': 'ribbonFxLowerRight',
}

const shadowItem = (key: string): EffectItem => {
  const { color, blurRad, dist, dirDeg, ...rest } = SHADOW_PRESETS[key]!
  return {
    key: `shadow-${key}`,
    label: key.startsWith('p-')
      ? 'ribbonFxPerspectiveDir'
      : key.startsWith('in-')
        ? 'ribbonFxInside'
        : 'ribbonFxOffset',
    dir: DIR_LABEL[key.startsWith('in-') ? key.slice(3) : key]!,
    effects: { shadow: { color, blurRad, dist, dirDeg, ...rest, blackAsPreset: true } },
  }
}

const SHADOW_SECTION: EffectSection = {
  id: 'shadow',
  title: 'paneEffShadow',
  groups: [
    {
      title: 'paneEffNoShadow',
      items: [{ key: 'shadow-none', label: 'paneEffNone', effects: { shadow: null } }],
    },
    { title: 'paneEffOuter', cols: 3, items: SHADOW_GAL_OUTER.map(shadowItem) },
    { title: 'paneEffInner', cols: 3, items: SHADOW_GAL_INNER.map(shadowItem) },
    { title: 'paneEffPerspective', cols: 3, items: SHADOW_GAL_PERSP.map(shadowItem) },
  ],
  options: { label: 'ribbonFxShadowOptions', pane: 'shadow' },
}

export type ReflectionKind = 'tight' | 'half' | 'full'
export const REFLECTION_KIND_LABELS: Record<ReflectionKind, StringKey> = {
  tight: 'paneEffReflTight',
  half: 'paneEffReflHalf',
  full: 'paneEffReflFull',
}
type Reflection = NonNullable<SetEffectsPatch['reflection']>
export interface ReflectionPreset {
  /** `tight-4`: the kind, and how many points below the object it sits */
  key: string
  kind: ReflectionKind
  offsetPt: number
  reflection: Reflection
}
const refl = (
  kind: ReflectionKind,
  offsetPt: number,
  startA: number,
  endPos: number,
  endA = 0.003,
  dist = pt(offsetPt),
): ReflectionPreset => ({
  key: `${kind}-${offsetPt}`,
  kind,
  offsetPt,
  reflection: { blurRad: 6350, startA, endA, endPos, dist },
})

/** The nine variations on a shape or a picture, in the gallery's rows: touching, 4 pt, 8 pt */
export const REFLECTION_PRESETS: readonly ReflectionPreset[] = [
  refl('tight', 0, 0.52, 0.35),
  refl('half', 0, 0.5, 0.55),
  refl('full', 0, 0.5, 0.9),
  refl('tight', 4, 0.5, 0.385),
  refl('half', 4, 0.5, 0.555),
  refl('full', 4, 0.5, 0.9),
  refl('tight', 8, 0.5, 0.4, 0.00275),
  refl('half', 8, 0.5, 0.555),
  refl('full', 8, 0.5, 0.92, 0.00295),
]

// what PowerPoint calls 4 and 8 points on text sits this far below it (EMU)
const TEXT_OFFSET = { 4: 29997, 8: 60007 } as const
const textRefl = (offsetPt: 0 | 4 | 8): ReflectionPreset[] => {
  const dist = offsetPt ? TEXT_OFFSET[offsetPt] : 0
  return [
    offsetPt ? refl('tight', offsetPt, 0.5, 0.5, 0.003, dist) : refl('tight', 0, 0.55, 0.455),
    refl('half', offsetPt, 0.6, offsetPt ? 0.6 : 0.58, 0.009, dist),
    refl('full', offsetPt, 0.55, 0.85, 0.0005, dist),
  ]
}
/** The same nine on text, which has numbers of its own */
export const TEXT_REFLECTION_PRESETS: readonly ReflectionPreset[] = [
  ...textRefl(0),
  ...textRefl(4),
  ...textRefl(8),
]

/** The variation a reflection is, by its values: 'none', a preset key, or '' for no preset */
export function reflectionPresetKey(
  r: Pick<Reflection, 'startA' | 'endPos' | 'dist'> | null | undefined,
  presets: readonly ReflectionPreset[] = REFLECTION_PRESETS,
): string {
  if (!r) return 'none'
  return (
    presets.find(
      ({ reflection: p }) =>
        near(r.endPos, p.endPos, 0.002) &&
        near(r.dist, p.dist, 700) &&
        near(r.startA, p.startA, 0.005),
    )?.key ?? ''
  )
}

const reflectionSection = (presets: readonly ReflectionPreset[]): EffectSection => ({
  id: 'reflection',
  title: 'paneEffReflection',
  groups: [
    {
      title: 'paneEffNoReflection',
      items: [{ key: 'refl-none', label: 'paneEffNone', effects: { reflection: null } }],
    },
    {
      title: 'ribbonFxReflVariations',
      cols: 3,
      items: presets.map((p): EffectItem => ({
        key: `refl-${p.key}`,
        label: REFLECTION_KIND_LABELS[p.kind],
        suffix: p.offsetPt
          ? { key: 'paneEffReflOffset', vars: { n: p.offsetPt } }
          : { key: 'paneEffReflTouch' },
        effects: { reflection: p.reflection },
      })),
    },
  ],
  options: { label: 'ribbonFxReflOptions', pane: 'reflection' },
})
const REFLECTION_SECTION = reflectionSection(REFLECTION_PRESETS)
const TEXT_REFLECTION_SECTION = reflectionSection(TEXT_REFLECTION_PRESETS)

export const GLOW_SIZES_PT = [5, 8, 11, 18] as const

/** Glow variations: four sizes of each accent colour at 40% opacity, written as the theme colour */
const glowSection = (accents: readonly string[]): EffectSection => ({
  id: 'glow',
  title: 'paneEffGlow',
  groups: [
    {
      title: 'ribbonFxNoGlow',
      items: [{ key: 'glow-none', label: 'paneEffNone', effects: { glow: null } }],
    },
    {
      title: 'ribbonFxGlowVariations',
      cols: 3,
      items: GLOW_SIZES_PT.flatMap((n) =>
        accents.map((hex, i): EffectItem => ({
          key: `glow-${n}-${i + 1}`,
          label: 'ribbonFxGlowItem',
          vars: { n, k: i + 1 },
          effects: {
            glow: {
              color: `#${hex.replace(/^#/, '').slice(0, 6)}66`,
              radius: pt(n),
              scheme: `accent${i + 1}`,
            },
          },
        })),
      ),
    },
  ],
  options: { label: 'ribbonFxGlowOptions', pane: 'glow' },
})

export const SOFT_EDGE_SIZES_PT = [1, 2.5, 5, 10, 25, 50] as const

const SOFT_EDGES_SECTION: EffectSection = {
  id: 'softEdges',
  title: 'paneEffSoftEdge',
  groups: [
    {
      title: 'ribbonFxNoSoftEdges',
      items: [{ key: 'soft-none', label: 'paneEffNone', effects: { softEdge: null } }],
    },
    {
      title: 'ribbonFxSoftVariations',
      items: SOFT_EDGE_SIZES_PT.map((n): EffectItem => ({
        key: `soft-${n}`,
        label: 'ribbonFxSoftItem',
        vars: { n },
        effects: { softEdge: pt(n) },
      })),
    },
  ],
  options: { label: 'ribbonFxSoftOptions', pane: 'softEdges' },
}

/** The twelve top bevels in gallery order: ST_BevelPresetType with the gallery's width and height (EMU) */
export const BEVELS: ReadonlyArray<
  readonly [prst: string, label: StringKey, w: number, h: number]
> = [
  ['circle', 'ribbonFxBevelCircle', 76200, 76200],
  ['relaxedInset', 'ribbonFxBevelRelaxedInset', 76200, 76200],
  ['cross', 'ribbonFxBevelCross', 139700, 76200],
  ['coolSlant', 'ribbonFxBevelCoolSlant', 165100, 76200],
  ['angle', 'ribbonFxBevelAngle', 76200, 76200],
  ['softRound', 'ribbonFxBevelSoftRound', 152400, 50800],
  ['convex', 'ribbonFxBevelConvex', 76200, 76200],
  ['slope', 'ribbonFxBevelSlope', 76200, 76200],
  ['divot', 'ribbonFxBevelDivot', 139700, 139700],
  ['riblet', 'ribbonFxBevelRiblet', 101600, 76200],
  ['hardEdge', 'ribbonFxBevelHardEdge', 114300, 76200],
  ['artDeco', 'ribbonFxBevelArtDeco', 114300, 76200],
]

/** Depth PowerPoint gives text along with a bevel */
export const TEXT_BEVEL_EXTRUSION = 57150

/** Bevels on text are half the size of the shape ones, on a body with a little depth */
const bevelSection = (text: boolean): EffectSection => ({
  id: 'bevel',
  title: 'ribbonFxBevel',
  groups: [
    {
      title: 'ribbonFxNoBevel',
      items: [
        {
          key: 'bevel-none',
          label: 'paneEffNone',
          effects: { bevel: null, ...(text ? { extrusion: null } : {}) },
        },
      ],
    },
    {
      title: 'ribbonFxBevel',
      cols: 3,
      items: BEVELS.map(([prst, label, w, h]): EffectItem => ({
        key: `bevel-${prst}`,
        label,
        effects: text
          ? { bevel: { prst, w: w / 2, h: h / 2 }, extrusion: TEXT_BEVEL_EXTRUSION }
          : { bevel: { prst, w, h } },
      })),
    },
  ],
  options: { label: 'ribbonFx3dOptions', pane: 'bevel' },
})
const BEVEL_SECTION = bevelSection(false)
const TEXT_BEVEL_SECTION = bevelSection(true)

type Camera = readonly [prst: string, label: StringKey]
/** The 25 rotations in gallery order: ST_PresetCameraType by PowerPoint's name for it */
export const ROTATIONS: ReadonlyArray<{ title: StringKey; cameras: readonly Camera[] }> = [
  {
    title: 'ribbonFxParallel',
    cameras: [
      ['isometricLeftDown', 'ribbonFxRotIsoLeftDown'],
      ['isometricRightUp', 'ribbonFxRotIsoRightUp'],
      ['isometricTopUp', 'ribbonFxRotIsoTopUp'],
      ['isometricBottomDown', 'ribbonFxRotIsoBottomDown'],
      ['isometricOffAxis1Left', 'ribbonFxRotOffAxis1Left'],
      ['isometricOffAxis1Right', 'ribbonFxRotOffAxis1Right'],
      ['isometricOffAxis1Top', 'ribbonFxRotOffAxis1Top'],
      ['isometricOffAxis2Left', 'ribbonFxRotOffAxis2Left'],
      ['isometricOffAxis2Right', 'ribbonFxRotOffAxis2Right'],
      ['isometricOffAxis2Top', 'ribbonFxRotOffAxis2Top'],
    ],
  },
  {
    title: 'paneEffPerspective',
    cameras: [
      ['perspectiveFront', 'ribbonFxRotPerspFront'],
      ['perspectiveLeft', 'ribbonFxRotPerspLeft'],
      ['perspectiveRight', 'ribbonFxRotPerspRight'],
      ['perspectiveBelow', 'ribbonFxRotPerspBelow'],
      ['perspectiveAbove', 'ribbonFxRotPerspAbove'],
      ['perspectiveRelaxedModerately', 'ribbonFxRotPerspRelaxedMod'],
      ['perspectiveRelaxed', 'ribbonFxRotPerspRelaxed'],
      ['perspectiveContrastingLeftFacing', 'ribbonFxRotPerspContrastLeft'],
      ['perspectiveContrastingRightFacing', 'ribbonFxRotPerspContrastRight'],
      ['perspectiveHeroicExtremeLeftFacing', 'ribbonFxRotPerspHeroicLeft'],
      ['perspectiveHeroicExtremeRightFacing', 'ribbonFxRotPerspHeroicRight'],
    ],
  },
  {
    title: 'ribbonFxOblique',
    cameras: [
      ['obliqueTopLeft', 'ribbonFxRotObliqueTopLeft'],
      ['obliqueTopRight', 'ribbonFxRotObliqueTopRight'],
      ['obliqueBottomLeft', 'ribbonFxRotObliqueBottomLeft'],
      ['obliqueBottomRight', 'ribbonFxRotObliqueBottomRight'],
    ],
  },
]

const ROTATION_SECTION: EffectSection = {
  id: 'rotation',
  title: 'ribbonFx3dRotation',
  groups: [
    {
      title: 'ribbonFxNoRotation',
      items: [{ key: 'rot-none', label: 'paneEffNone', effects: { camera: null } }],
    },
    ...ROTATIONS.map((g): EffectGroup => ({
      title: g.title,
      cols: 2,
      items: g.cameras.map(([prst, label]): EffectItem => ({
        key: `rot-${prst}`,
        label,
        effects: { camera: { prst } },
      })),
    })),
  ],
  options: { label: 'ribbonFx3dRotationOptions', pane: 'rotation' },
}

const turn = (lat: number, lon: number, rev: number) => ({ lat, lon, rev })
const FLAT_CAMERA = { prst: 'orthographicFront', rot: turn(0, 0, 0) }
const rig = (name: string, rev = 0): NonNullable<SetEffectsPatch['lightRig']> => ({
  rig: name,
  dir: 't',
  rot: turn(0, 0, rev),
})
const black = (pct: number) =>
  `#000000${Math.round((pct / 100) * 255)
    .toString(16)
    .padStart(2, '0')
    .toUpperCase()}`
/** A preset's shadow: centred on the shape and turning with it */
const shdw = (
  pct: number,
  blurRad: number,
  dist: number,
  dirDeg: number,
  scale?: number,
): NonNullable<SetEffectsPatch['shadow']> => ({
  color: pct >= 100 ? '#000000' : black(pct),
  blurRad,
  dist,
  dirDeg,
  algn: 'ctr',
  rotWithShape: true,
  ...(scale ? { sx: scale, sy: scale } : {}),
})
// everything a preset can set, so one preset leaves nothing of another behind
const NO_3D = {
  material: null,
  extrusion: null,
  contour: null,
  camera: null,
  bevelBottom: null,
} as const
// None also puts the light back, so nothing of the preset's scene is left
const NO_SCENE = { ...NO_3D, bevel: null, lightRig: null } as const
const WHITE = '#FFFFFF'

/** PowerPoint's twelve presets, in its order: a bevel with its lighting, most with a shadow */
export const PRESETS: readonly EffectPick[] = [
  {
    ...NO_3D,
    shadow: shdw(100, 107950, 12700, 90),
    camera: FLAT_CAMERA,
    lightRig: rig('soft'),
    material: 'matte',
    contour: { w: 44450, color: WHITE },
    bevel: { prst: 'artDeco', w: 63500, h: 63500 },
  },
  {
    ...NO_3D,
    shadow: shdw(32, 44450, 27940, 90),
    camera: FLAT_CAMERA,
    lightRig: rig('balanced', 8700000),
    bevel: { prst: 'circle', w: 190500, h: 38100 },
  },
  {
    ...NO_3D,
    shadow: null,
    camera: FLAT_CAMERA,
    lightRig: rig('contrasting', 7800000),
    bevel: { prst: 'circle', w: 139700, h: 139700 },
  },
  {
    ...NO_3D,
    shadow: shdw(30, 190500, 228600, 45),
    camera: FLAT_CAMERA,
    lightRig: rig('glow', 4800000),
    material: 'matte',
    bevel: { prst: 'circle', w: 127000, h: 63500 },
  },
  {
    ...NO_3D,
    shadow: shdw(28, 149987, 250190, 141),
    camera: FLAT_CAMERA,
    lightRig: rig('contrasting', 1500000),
    material: 'metal',
    bevel: { prst: 'circle', w: 88900, h: 88900 },
  },
  {
    ...NO_3D,
    shadow: shdw(30, 57785, 33020, 53),
    camera: FLAT_CAMERA,
    lightRig: rig('brightRoom', 600000),
    material: 'metal',
    bevel: { prst: 'angle', w: 38100, h: 57150 },
  },
  {
    ...NO_3D,
    shadow: null,
    camera: FLAT_CAMERA,
    lightRig: rig('glow', 14100000),
    material: 'softEdge',
    bevel: { prst: 'artDeco', w: 127000, h: 76200 },
  },
  {
    ...NO_3D,
    shadow: null,
    camera: FLAT_CAMERA,
    lightRig: rig('chilly', 18480000),
    material: 'clear',
    bevel: { prst: 'circle', w: 76200, h: 63500 },
  },
  {
    ...NO_3D,
    shadow: shdw(33, 225425, 50800, 87),
    camera: { prst: 'perspectiveFront', fov: 3300000, rot: turn(486000, 19530000, 174000) },
    lightRig: rig('harsh', 3000000),
    extrusion: 254000,
    contour: { w: 19050, color: WHITE },
    bevel: { prst: 'angle', w: 82550, h: 44450 },
    bevelBottom: { prst: 'angle', w: 82550, h: 44450 },
  },
  {
    ...NO_3D,
    shadow: shdw(43, 317500, 0, 45),
    camera: { prst: 'perspectiveFront', fov: 2700000, rot: turn(19086000, 19067999, 3108000) },
    lightRig: rig('threePt'),
    extrusion: 38100,
    material: 'clear',
    bevel: { prst: 'softRound', w: 260350, h: 50800 },
    bevelBottom: { prst: 'softRound' },
  },
  {
    ...NO_3D,
    shadow: shdw(45, 127000, 38100, 45),
    camera: { prst: 'perspectiveFront', fov: 2700000, rot: turn(20376000, 1938000, 20112001) },
    lightRig: rig('soft'),
    material: 'translucentPowder',
    bevel: { prst: 'softRound', w: 203200, h: 50800 },
  },
  {
    ...NO_3D,
    shadow: shdw(18, 184150, 241300, 192, 1.1),
    camera: { prst: 'perspectiveFront', fov: 5100000, rot: turn(0, 2100000, 0) },
    lightRig: rig('flood', 13800000),
    extrusion: 107950,
    material: 'plastic',
    bevel: { prst: 'divot', w: 82550, h: 63500 },
    bevelBottom: { prst: 'circle' },
  },
]

const PRESET_SECTION: EffectSection = {
  id: 'preset',
  title: 'ribbonFxPreset',
  groups: [
    {
      title: 'ribbonFxNoPresets',
      items: [
        {
          key: 'preset-none',
          label: 'paneEffNone',
          // the 3-D part alone: a shadow stays, as in PowerPoint
          effects: NO_SCENE,
        },
      ],
    },
    {
      title: 'paneEffPreset',
      cols: 4,
      items: PRESETS.map((effects, i): EffectItem => ({
        key: `preset-${i + 1}`,
        label: 'ribbonFxPresetN',
        vars: { n: i + 1 },
        effects,
      })),
    },
  ],
}

/** Shape Effects: PowerPoint's seven categories, in its order */
export const shapeEffectSections = (accents: readonly string[]): EffectSection[] => [
  PRESET_SECTION,
  SHADOW_SECTION,
  REFLECTION_SECTION,
  glowSection(accents),
  SOFT_EDGES_SECTION,
  BEVEL_SECTION,
  ROTATION_SECTION,
]

/** Picture Effects: the categories the canvas draws on a picture */
export const pictureEffectSections = (accents: readonly string[]): EffectSection[] => [
  SHADOW_SECTION,
  REFLECTION_SECTION,
  glowSection(accents),
  SOFT_EDGES_SECTION,
]

type Warp = readonly [prst: string, label: StringKey]
/** Transform picks in PowerPoint's gallery order: under Warp the four path names come again, as the filled (pour) kinds */
export const WARP_GROUPS: ReadonlyArray<{ title: StringKey; warps: readonly Warp[] }> = [
  {
    title: 'ribbonFxFollowPath',
    warps: [
      ['textArchUp', 'ribbonFxWarpArch'],
      ['textArchDown', 'ribbonFxWarpArchDown'],
      ['textCircle', 'ribbonFxWarpCircle'],
      ['textButton', 'ribbonFxWarpButton'],
    ],
  },
  {
    title: 'ribbonFxWarp',
    warps: [
      ['textPlain', 'ribbonFxWarpSquare'],
      ['textStop', 'ribbonFxWarpStop'],
      ['textTriangle', 'ribbonFxWarpTriangleUp'],
      ['textTriangleInverted', 'ribbonFxWarpTriangleDown'],
      ['textChevron', 'ribbonFxWarpChevronUp'],
      ['textChevronInverted', 'ribbonFxWarpChevronDown'],
      ['textRingInside', 'ribbonFxWarpRingInside'],
      ['textRingOutside', 'ribbonFxWarpRingOutside'],
      ['textArchUpPour', 'ribbonFxWarpArch'],
      ['textArchDownPour', 'ribbonFxWarpArchDown'],
      ['textCirclePour', 'ribbonFxWarpCircle'],
      ['textButtonPour', 'ribbonFxWarpButton'],
      ['textCurveUp', 'ribbonFxWarpCurveUp'],
      ['textCurveDown', 'ribbonFxWarpCurveDown'],
      ['textCanUp', 'ribbonFxWarpCanUp'],
      ['textCanDown', 'ribbonFxWarpCanDown'],
      ['textWave1', 'ribbonFxWarpWaveDown'],
      ['textWave2', 'ribbonFxWarpWaveUp'],
      ['textDoubleWave1', 'ribbonFxWarpDoubleWaveDownUp'],
      ['textWave4', 'ribbonFxWarpDoubleWaveUpDown'],
      ['textInflate', 'ribbonFxWarpInflate'],
      ['textDeflate', 'ribbonFxWarpDeflate'],
      ['textInflateBottom', 'ribbonFxWarpInflateBottom'],
      ['textDeflateBottom', 'ribbonFxWarpDeflateBottom'],
      ['textInflateTop', 'ribbonFxWarpInflateTop'],
      ['textDeflateTop', 'ribbonFxWarpDeflateTop'],
      ['textDeflateInflate', 'ribbonFxWarpDeflateInflate'],
      ['textDeflateInflateDeflate', 'ribbonFxWarpDeflateInflateDeflate'],
      ['textFadeRight', 'ribbonFxWarpFadeRight'],
      ['textFadeLeft', 'ribbonFxWarpFadeLeft'],
      ['textFadeUp', 'ribbonFxWarpFadeUp'],
      ['textFadeDown', 'ribbonFxWarpFadeDown'],
      ['textSlantUp', 'ribbonFxWarpSlantUp'],
      ['textSlantDown', 'ribbonFxWarpSlantDown'],
      ['textCascadeUp', 'ribbonFxWarpCascadeUp'],
      ['textCascadeDown', 'ribbonFxWarpCascadeDown'],
    ],
  },
]

const TRANSFORM_SECTION: EffectSection = {
  id: 'transform',
  title: 'ribbonFxTransform',
  groups: [
    {
      title: 'ribbonFxNoTransform',
      items: [{ key: 'warp-none', label: 'ribbonFxNoTransform', effects: { warp: null } }],
    },
    ...WARP_GROUPS.map((g): EffectGroup => ({
      title: g.title,
      cols: 3,
      items: g.warps.map(([prst, label]): EffectItem => ({
        key: `warp-${prst}`,
        label,
        effects: { warp: { prst } },
      })),
    })),
  ],
}

/** Text Effects: PowerPoint's six categories, in its order */
export const textEffectSections = (accents: readonly string[]): EffectSection[] => [
  SHADOW_SECTION,
  TEXT_REFLECTION_SECTION,
  glowSection(accents),
  TEXT_BEVEL_SECTION,
  ROTATION_SECTION,
  TRANSFORM_SECTION,
]

export function effectItemLabel(
  item: EffectItem,
  t: (key: StringKey, vars?: Record<string, string | number>) => string,
): string {
  const name = t(item.label, { ...item.vars, ...(item.dir ? { dir: t(item.dir) } : {}) })
  return item.suffix ? `${name}: ${t(item.suffix.key, item.suffix.vars)}` : name
}

/** the deck theme's six accent colours, Office's when the deck has none to give */
export function accentColors(scheme: { colors: Record<string, string> } | null): string[] {
  const office = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47']
  return office.map((dflt, i) => scheme?.colors[`accent${i + 1}`] ?? dflt)
}
