/**
 * The Entrance, Emphasis and Exit galleries of the Animations tab: which effects each
 * offers, under which names and in which order, as PowerPoint for Mac lists them.
 */
import {
  MOTION_PATH_FAMILIES,
  modelMotionPath,
  motionPathFamilyOf,
  motionPathPresetFor,
} from '@genoffice/pptx-engine/anim-presets'
import type {
  AnimPresetKind,
  MotionPathFamily,
  MotionPathFamilyId,
} from '@genoffice/pptx-engine/anim-presets'
import type { AnimEffectKind, AnimationItem } from '../shared/ipc'
import type { StringKey } from './i18n/locale'

export type AnimGalleryClass = 'entr' | 'emph' | 'exit' | 'media'

export interface AnimGalleryEntry {
  kind: AnimEffectKind
  label: StringKey
}

interface AnimGallerySection {
  /** Category heading; absent where PowerPoint's own heading is not known */
  title?: StringKey
  entries: AnimGalleryEntry[]
}

const e = (kind: AnimEffectKind, label: StringKey): AnimGalleryEntry => ({ kind, label })

export const ANIM_GALLERY: Record<AnimGalleryClass, AnimGallerySection[]> = {
  entr: [
    {
      entries: [
        e('appear', 'ribbonAnimAppear'),
        e('blinds', 'ribbonTransBlinds'),
        e('checkerboard', 'ribbonTransCheckerboard'),
        e('dissolveIn', 'ribbonAnimDissolveIn'),
        e('flyIn', 'ribbonAnimFlyIn'),
        e('peekIn', 'ribbonAnimPeekIn'),
        e('randomBars', 'ribbonTransRandomBars'),
        e('shapeIn', 'ribbonTransShape'),
        e('splitIn', 'ribbonAnimSplit'),
        e('strips', 'ribbonAnimStrips'),
        e('wedge', 'ribbonTransWedge'),
        e('wheel', 'ribbonAnimWheel'),
        e('wipe', 'ribbonAnimWipe'),
        e('expand', 'ribbonAnimExpand'),
        e('fade', 'ribbonAnimFade'),
        e('swivel', 'ribbonAnimSwivel'),
        e('fadedZoom', 'ribbonAnimZoom'),
        e('centerRevolve', 'ribbonAnimCenterRevolve'),
        e('ascend', 'ribbonAnimFloatIn'),
        e('growTurn', 'ribbonAnimGrowTurn'),
        e('riseUp', 'ribbonAnimRiseUp'),
        e('spinner', 'ribbonAnimSpinner'),
        e('zoom', 'ribbonAnimBasicZoom'),
        e('stretch', 'ribbonAnimStretch'),
        e('boomerang', 'ribbonAnimBoomerang'),
        e('bounce', 'ribbonAnimBounce'),
        e('credits', 'ribbonAnimCredits'),
        e('curveUp', 'ribbonAnimCurveUp'),
        e('floatAcross', 'ribbonAnimFloat'),
        e('pinwheel', 'ribbonAnimPinwheel'),
        e('spiralIn', 'ribbonAnimSpiralIn'),
        e('basicSwivel', 'ribbonAnimBasicSwivel'),
      ],
    },
  ],
  emph: [
    {
      entries: [
        e('fillColor', 'ribbonAnimFillColor'),
        e('grow', 'ribbonAnimGrowShrink'),
        e('lineColor', 'ribbonAnimLineColor'),
        e('spin', 'ribbonAnimSpin'),
        e('transparency', 'ribbonTransparency'),
        e('complementaryColor', 'ribbonAnimComplementary'),
        e('complementaryColor2', 'ribbonAnimComplementary2'),
        e('contrastingColor', 'ribbonAnimContrasting'),
        e('darken', 'ribbonAnimDarken'),
        e('desaturate', 'ribbonAnimDesaturate'),
        e('lighten', 'ribbonAnimLighten'),
        e('objectColor', 'ribbonAnimObjectColor'),
        e('pulse', 'ribbonAnimPulse'),
        e('colorPulse', 'ribbonAnimColorPulse'),
        e('teeter', 'ribbonAnimTeeter'),
      ],
    },
  ],
  exit: [
    {
      title: 'ribbonAnimCatBasic',
      entries: [
        e('blindsOut', 'ribbonTransBlinds'),
        e('checkerboardOut', 'ribbonTransCheckerboard'),
        e('disappear', 'ribbonAnimDisappear'),
        e('dissolveOut', 'ribbonAnimDissolveOut'),
        e('flyOut', 'ribbonAnimFlyOut'),
        e('peekOut', 'ribbonAnimPeekOut'),
        e('randomBarsOut', 'ribbonTransRandomBars'),
        e('shapeOut', 'ribbonTransShape'),
        e('splitOut', 'ribbonAnimSplit'),
        e('stripsOut', 'ribbonAnimStrips'),
        e('wedgeOut', 'ribbonTransWedge'),
        e('wheelOut', 'ribbonAnimWheel'),
        e('wipeOut', 'ribbonAnimWipe'),
      ],
    },
    {
      title: 'ribbonTransSubtle',
      entries: [
        e('contract', 'ribbonAnimContract'),
        e('fadeOut', 'ribbonAnimFade'),
        e('swivelOut', 'ribbonAnimSwivel'),
        e('fadedZoomOut', 'ribbonAnimZoom'),
      ],
    },
    {
      title: 'ribbonAnimCatModerate',
      entries: [
        e('centerRevolveOut', 'ribbonAnimCenterRevolve'),
        e('collapse', 'ribbonAnimCollapse'),
        e('ascendOut', 'ribbonAnimFloatOut'),
        e('shrinkTurn', 'ribbonAnimShrinkTurn'),
        e('sinkDown', 'ribbonAnimSinkDown'),
        e('spinnerOut', 'ribbonAnimSpinner'),
        e('zoomOut', 'ribbonAnimBasicZoom'),
        e('stretchy', 'ribbonAnimStretchy'),
      ],
    },
    {
      title: 'ribbonTransExciting',
      entries: [
        e('boomerangOut', 'ribbonAnimBoomerang'),
        e('bounceOut', 'ribbonAnimBounce'),
        e('creditsOut', 'ribbonAnimCredits'),
        e('curveDown', 'ribbonAnimCurveDown'),
        e('floatAcrossOut', 'ribbonAnimFloat'),
        e('pinwheelOut', 'ribbonAnimPinwheel'),
        e('spiralOut', 'ribbonAnimSpiralOut'),
        e('basicSwivelOut', 'ribbonAnimBasicSwivel'),
      ],
    },
  ],
  media: [
    {
      entries: [
        e('mediaPlay', 'ribbonAnimMediaPlay'),
        e('mediaPause', 'ribbonAnimMediaPause'),
        e('mediaStop', 'ribbonAnimMediaStop'),
      ],
    },
  ],
}

export const animGalleryEntries = (cls: AnimGalleryClass): AnimGalleryEntry[] =>
  ANIM_GALLERY[cls].flatMap((s) => s.entries)

/** Effects on the ribbon itself per gallery; the rest are in its drop-down. */
export const ANIM_STRIP = 5

/**
 * The strip of a gallery: its first few, with the effect in use taking the last place
 * when it is further down.
 */
export function animGalleryStrip(
  cls: AnimGalleryClass,
  current: AnimEffectKind | null,
): AnimGalleryEntry[] {
  const all = animGalleryEntries(cls)
  const strip = all.slice(0, ANIM_STRIP)
  const used = all.find((a) => a.kind === current)
  if (used && !strip.includes(used)) strip[strip.length - 1] = used
  return strip
}

/** Presets no gallery lists, under the name of the gallery entry they are a variant of. */
const UNLISTED: Partial<Record<AnimPresetKind, StringKey>> = {
  compress: 'ribbonAnimStretchy',
  descend: 'ribbonAnimFloatIn',
  descendOut: 'ribbonAnimFloatOut',
}

const LABELS = new Map<AnimEffectKind, StringKey>(
  Object.values(ANIM_GALLERY).flatMap((sections) =>
    sections.flatMap((s) => s.entries.map((a) => [a.kind, a.label] as const)),
  ),
)

/** The gallery name of an effect; undefined for the ones only the Animation pane names. */
export function animGalleryLabel(kind: AnimEffectKind): StringKey | undefined {
  return LABELS.get(kind) ?? UNLISTED[kind as AnimPresetKind]
}

export interface MotionPathEntry {
  /** PowerPoint's presetID */
  id: number
  label: StringKey
  /** the path as an effect holds it */
  path: string
}

export interface MotionPathFamilyEntry {
  id: MotionPathFamilyId
  label: StringKey
  /** heading of its paths in Effect Options */
  heading: StringKey
  /** named as Effect Options names them; the first is the path the family applies */
  variants: MotionPathEntry[]
}

const FAMILY_LABEL: Record<MotionPathFamilyId, [label: StringKey, heading: StringKey]> = {
  arcs: ['ribbonPathFamArcs', 'ribbonEffectDirection'],
  lines: ['ribbonPathFamLines', 'ribbonEffectDirection'],
  loops: ['ribbonPathFamLoops', 'ribbonPathFamLoops'],
  shapes: ['ribbonPathFamShapes', 'ribbonPathFamShapes'],
  turns: ['ribbonPathFamTurns', 'ribbonEffectDirection'],
  bounce: ['ribbonPathFamBounce', 'ribbonEffectDirection'],
  invertedShape: ['ribbonPathFamInvertedShape', 'ribbonPathFamShapes'],
  specialCurve: ['ribbonPathFamSpecialCurve', 'ribbonPathHeadCurves'],
  specialShape: ['ribbonPathFamSpecialShape', 'ribbonPathFamShapes'],
  spiral: ['ribbonPathFamSpiral', 'ribbonEffectDirection'],
  star: ['ribbonPathFamStar', 'ribbonPathHeadPoints'],
  waves: ['ribbonPathFamWaves', 'ribbonPathFamWaves'],
}

/** Paths Effect Options lists without the family's name in front. */
const SHORT_LABEL: Record<string, StringKey> = {
  ArcDown: 'ribbonPathDown',
  ArcLeft: 'ribbonPathLeft',
  ArcRight: 'ribbonPathRight',
  ArcUp: 'ribbonPathUp',
  BounceLeft: 'ribbonPathLeft',
  BounceRight: 'ribbonPathRight',
  SpiralLeft: 'ribbonPathLeft',
  SpiralRight: 'ribbonPathRight',
  InvertedSquare: 'ribbonPathSquare',
  InvertedTriangle: 'ribbonPathTriangle',
}

const pathLabel = (name: string): StringKey => `ribbonPath${name}` as StringKey

const familyEntry = (f: MotionPathFamily): MotionPathFamilyEntry => ({
  id: f.id,
  label: FAMILY_LABEL[f.id][0],
  heading: FAMILY_LABEL[f.id][1],
  variants: f.presets.map((m) => ({
    id: m.id,
    label: SHORT_LABEL[m.name] ?? pathLabel(m.name),
    path: modelMotionPath(m.path),
  })),
})

const PATH_GROUP_TITLE: Record<MotionPathFamily['group'], StringKey> = {
  basic: 'ribbonAnimCatBasic',
  complex: 'ribbonPathCatComplex',
}

/** The Path Animation list: PowerPoint for Mac's families under its headings. */
export const MOTION_PATH_GALLERY: Array<{ title: StringKey; entries: MotionPathFamilyEntry[] }> = (
  ['basic', 'complex'] as const
).map((group) => ({
  title: PATH_GROUP_TITLE[group],
  entries: MOTION_PATH_FAMILIES.filter((f) => f.group === group).map(familyEntry),
}))

/** The family a path effect is one of; undefined for a path of its own. */
export function motionPathFamilyEntry(
  item: Pick<AnimationItem, 'effect' | 'motionPath' | 'pathPreset'>,
): MotionPathFamilyEntry | undefined {
  const family = motionPathFamilyOf(motionPathPresetFor(item))
  return family && familyEntry(family)
}

/** The name of the preset path an effect is; undefined for a path of its own. */
export function motionPathLabel(
  item: Pick<AnimationItem, 'effect' | 'motionPath' | 'pathPreset'>,
): StringKey | undefined {
  const preset = motionPathPresetFor(item)
  return preset && pathLabel(preset.name)
}

/**
 * The box a path covers, for drawing it as an icon. Control points count, so a curve's
 * box may be a little larger than the curve.
 */
export function motionPathBox(path: string): { x: number; y: number; w: number; h: number } {
  const tokens = path.match(/[MLCZ]|-?(?:\d*\.\d+|\d+)(?:e-?\d+)?/gi) ?? []
  let cmd = 'M'
  let cx = 0
  let cy = 0
  let minX = 0
  let minY = 0
  let maxX = 0
  let maxY = 0
  const nums: number[] = []
  const flush = (): void => {
    const rel = cmd !== cmd.toUpperCase()
    for (let i = 0; i + 1 < nums.length; i += 2) {
      const x = (rel ? cx : 0) + nums[i]!
      const y = (rel ? cy : 0) + nums[i + 1]!
      minX = Math.min(minX, x)
      minY = Math.min(minY, y)
      maxX = Math.max(maxX, x)
      maxY = Math.max(maxY, y)
      // the current point moves at the end of a segment: every pair of a line, every third of a curve
      if (cmd.toUpperCase() !== 'C' || i % 6 === 4) {
        cx = x
        cy = y
      }
    }
    nums.length = 0
  }
  for (const t of tokens) {
    if (/^[MLCZ]$/i.test(t)) {
      flush()
      cmd = t
    } else nums.push(Number(t))
  }
  flush()
  return { x: minX, y: minY, w: maxX - minX, h: maxY - minY }
}
