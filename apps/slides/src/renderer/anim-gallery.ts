/**
 * The Entrance, Emphasis and Exit galleries of the Animations tab: which effects each
 * offers, under which names and in which order, as PowerPoint for Mac lists them.
 */
import {
  MOTION_PATH_FAMILIES,
  modelMotionPath,
  motionPathFamilyOf,
  motionPathPresetFor,
  motionPathTokenRe,
} from '@genoffice/pptx-engine/anim-presets'
import type {
  AnimPresetKind,
  MotionPathFamily,
  MotionPathFamilyId,
} from '@genoffice/pptx-engine/anim-presets'
import type { AnimEffectKind, AnimationItem } from '../shared/ipc'
import type { StringKey } from './i18n/locale'
import type { PathDrawKind } from './motion-path-edit'

export type AnimGalleryClass = 'entr' | 'emph' | 'exit' | 'media'

/** The text of the selection as the galleries see it: none, text in a shape, or a text box. */
export type AnimSelectionText = 'none' | 'text' | 'textBox'

export interface AnimGalleryEntry {
  kind: AnimEffectKind
  label: StringKey
  /** listed only for a selection with text, or only for a text box */
  needs?: 'text' | 'textBox'
}

interface AnimGallerySection {
  title?: StringKey
  entries: AnimGalleryEntry[]
}

const e = (kind: AnimEffectKind, label: StringKey): AnimGalleryEntry => ({ kind, label })
const onText = (kind: AnimEffectKind, label: StringKey): AnimGalleryEntry => ({
  kind,
  label,
  needs: 'text',
})
const onTextBox = (kind: AnimEffectKind, label: StringKey): AnimGalleryEntry => ({
  kind,
  label,
  needs: 'textBox',
})

export const ANIM_GALLERY: Record<AnimGalleryClass, AnimGallerySection[]> = {
  entr: [
    {
      title: 'ribbonAnimCatBasic',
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
      ],
    },
    {
      title: 'ribbonTransSubtle',
      entries: [
        e('expand', 'ribbonAnimExpand'),
        e('fade', 'ribbonAnimFade'),
        e('swivel', 'ribbonAnimSwivel'),
        e('fadedZoom', 'ribbonAnimZoom'),
      ],
    },
    {
      title: 'ribbonAnimCatModerate',
      entries: [
        e('centerRevolve', 'ribbonAnimCenterRevolve'),
        e('ascend', 'ribbonAnimFloatIn'),
        e('growTurn', 'ribbonAnimGrowTurn'),
        e('riseUp', 'ribbonAnimRiseUp'),
        e('spinner', 'ribbonAnimSpinner'),
        e('zoom', 'ribbonAnimBasicZoom'),
        e('stretch', 'ribbonAnimStretch'),
      ],
    },
    {
      title: 'ribbonTransExciting',
      entries: [
        e('boomerang', 'ribbonAnimBoomerang'),
        e('bounce', 'ribbonAnimBounce'),
        e('credits', 'ribbonAnimCredits'),
        e('curveUp', 'ribbonAnimCurveUp'),
        onText('drop', 'ribbonAnimDrop'),
        onText('flip', 'ribbonTransFlip'),
        e('floatAcross', 'ribbonAnimFloat'),
        e('pinwheel', 'ribbonAnimPinwheel'),
        e('spiralIn', 'ribbonAnimSpiralIn'),
        e('basicSwivel', 'ribbonAnimBasicSwivel'),
        onText('whip', 'ribbonAnimWhip'),
      ],
    },
  ],
  emph: [
    {
      title: 'ribbonAnimCatBasic',
      entries: [
        e('fillColor', 'ribbonAnimFillColor'),
        onTextBox('fontColor', 'ribbonFontColor'),
        e('grow', 'ribbonAnimGrowShrink'),
        e('lineColor', 'ribbonAnimLineColor'),
        e('spin', 'ribbonAnimSpin'),
        e('transparency', 'ribbonTransparency'),
      ],
    },
    {
      title: 'ribbonTransSubtle',
      entries: [
        onTextBox('boldFlash', 'ribbonAnimBoldFlash'),
        onTextBox('brushColor', 'ribbonAnimBrushColor'),
        e('complementaryColor', 'ribbonAnimComplementary'),
        e('complementaryColor2', 'ribbonAnimComplementary2'),
        e('contrastingColor', 'ribbonAnimContrasting'),
        e('darken', 'ribbonAnimDarken'),
        e('desaturate', 'ribbonAnimDesaturate'),
        e('lighten', 'ribbonAnimLighten'),
        e('objectColor', 'ribbonAnimObjectColor'),
        e('pulse', 'ribbonAnimPulse'),
        onTextBox('underline', 'ribbonUnderline'),
      ],
    },
    {
      title: 'ribbonAnimCatModerate',
      entries: [
        e('colorPulse', 'ribbonAnimColorPulse'),
        onTextBox('growWithColor', 'ribbonAnimGrowWithColor'),
        onTextBox('shimmer', 'ribbonAnimShimmer'),
        e('teeter', 'ribbonAnimTeeter'),
      ],
    },
    {
      title: 'ribbonTransExciting',
      entries: [
        e('blink', 'ribbonAnimBlink'),
        onTextBox('boldReveal', 'ribbonAnimBoldReveal'),
        onTextBox('wave', 'ribbonAnimWave'),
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
        onText('dropOut', 'ribbonAnimDrop'),
        onText('flipOut', 'ribbonTransFlip'),
        e('floatAcrossOut', 'ribbonAnimFloat'),
        e('pinwheelOut', 'ribbonAnimPinwheel'),
        e('spiralOut', 'ribbonAnimSpiralOut'),
        e('basicSwivelOut', 'ribbonAnimBasicSwivel'),
        onText('whipOut', 'ribbonAnimWhip'),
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

const offered = (a: AnimGalleryEntry, text: AnimSelectionText): boolean =>
  !a.needs || text === 'textBox' || (a.needs === 'text' && text === 'text')

/** A gallery as it is listed for a selection: the text effects only where its text takes them. */
export const animGalleryFor = (
  cls: AnimGalleryClass,
  text: AnimSelectionText,
): AnimGallerySection[] =>
  ANIM_GALLERY[cls].map((s) => ({ ...s, entries: s.entries.filter((a) => offered(a, text)) }))

/** Effects on the ribbon itself per gallery; the rest are in its drop-down. */
export const ANIM_STRIP = 5

/**
 * The strip of a gallery: its first few, with the effect in use taking the last place
 * when it is further down.
 */
export function animGalleryStrip(
  cls: AnimGalleryClass,
  current: AnimEffectKind | null,
  text: AnimSelectionText = 'none',
): AnimGalleryEntry[] {
  const strip = animGalleryFor(cls, text)
    .flatMap((s) => s.entries)
    .slice(0, ANIM_STRIP)
  const used = animGalleryEntries(cls).find((a) => a.kind === current)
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

/** Path Animation > Custom, in PowerPoint for Mac's order; `icon` is a path that looks like what the tool draws. */
export const MOTION_PATH_CUSTOM: Array<{ kind: PathDrawKind; label: StringKey; icon: string }> = [
  {
    kind: 'curve',
    label: 'ribbonPathDrawCurve',
    icon: 'M 0 0.1 C 0.04 -0.02 0.09 -0.02 0.12 0.05 C 0.15 0.12 0.21 0.12 0.25 0',
  },
  {
    kind: 'freeform',
    label: 'ribbonPathDrawFreeform',
    icon: 'M 0 0.1 L 0.08 0 L 0.15 0.1 L 0.25 0.02',
  },
  { kind: 'line', label: 'ribbonPathDrawLine', icon: 'M 0 0 L 0.2 0.12' },
  {
    kind: 'scribble',
    label: 'ribbonPathDrawScribble',
    icon: 'M 0 0.06 C 0.03 -0.02 0.05 0.12 0.08 0.05 C 0.1 0 0.12 0.12 0.15 0.06 C 0.18 0.01 0.2 0.11 0.25 0.03',
  },
]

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
  const tokens = path.match(motionPathTokenRe('MLCZ')) ?? []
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
