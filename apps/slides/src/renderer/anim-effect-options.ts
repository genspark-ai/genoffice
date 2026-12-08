/** Effect Options of an animation, as PowerPoint for Mac lists them above Sequence. */
import {
  animOptionPicks,
  animOptionSections,
  animVariantOf,
  type AnimOptionSectionId,
} from '@genoffice/pptx-engine/anim-presets'
import type { AnimDirection, AnimEffectKind, AnimationItem } from '../shared/ipc'
import type { StringKey } from './i18n/locale'
import { ANIM_DIRECTION_LABEL, animDirectionOf, animDirectionsOf } from './transition-options'

/** What picking an option changes of the effect; a null variant is every option at its default. */
export interface AnimOptionPatch {
  direction?: AnimDirection
  variant?: string | null
  effect?: AnimEffectKind
}

export interface AnimOptionRow {
  id: string
  label?: StringKey
  /** Shown as it is: a percentage */
  text?: string
  active: boolean
  patch: AnimOptionPatch
}

export interface AnimOptionGroup {
  id: AnimOptionSectionId
  title: StringKey
  rows: AnimOptionRow[]
}

const TITLE: Record<AnimOptionSectionId, StringKey> = {
  direction: 'ribbonEffectDirection',
  shapes: 'ribbonPathFamShapes',
  spokes: 'ribbonEffSpokes',
  zoom: 'ribbonAnimZoom',
  vanishingPoint: 'ribbonEffVanishingPoint',
  amount: 'ribbonEffAmount',
}

const TO_LABEL: Record<AnimDirection, StringKey> = {
  bottom: 'ribbonToBottom',
  left: 'ribbonToLeft',
  right: 'ribbonToRight',
  top: 'ribbonToTop',
  bottomLeft: 'ribbonToBottomLeft',
  topLeft: 'ribbonToTopLeft',
  topRight: 'ribbonToTopRight',
  bottomRight: 'ribbonToBottomRight',
}

/** Exits PowerPoint names by the side the shape leaves to; a Wipe exit keeps "From". */
const LEAVES: ReadonlySet<AnimEffectKind> = new Set(['flyOut', 'peekOut', 'collapse'])

const sideLabel = (effect: AnimEffectKind, side: AnimDirection): StringKey =>
  (LEAVES.has(effect) ? TO_LABEL : ANIM_DIRECTION_LABEL)[side]

const CHOICE_LABEL: Record<string, StringKey> = {
  horizontal: 'ribbonTransHorizontal',
  vertical: 'ribbonTransVertical',
  across: 'ribbonEffAcross',
  down: 'ribbonPathDown',
  up: 'ribbonPathUp',
  in: 'ribbonTransIn',
  out: 'ribbonTransOut',
  horizontalIn: 'ribbonSplitHorizontalIn',
  horizontalOut: 'ribbonSplitHorizontalOut',
  verticalIn: 'ribbonSplitVerticalIn',
  verticalOut: 'ribbonSplitVerticalOut',
  leftDown: 'ribbonEffLeftDown',
  leftUp: 'ribbonEffLeftUp',
  rightDown: 'ribbonEffRightDown',
  rightUp: 'ribbonEffRightUp',
  circle: 'ribbonTransCircle',
  box: 'ribbonTransBox',
  diamond: 'ribbonPathDiamond',
  plus: 'ribbonPathPlus',
  1: 'ribbonEffSpokes1',
  2: 'ribbonEffSpokes2',
  3: 'ribbonEffSpokes3',
  4: 'ribbonEffSpokes4',
  8: 'ribbonEffSpokes8',
  inCenter: 'ribbonEffZoomInCenter',
  inSlightly: 'ribbonEffZoomInSlightly',
  outBottom: 'ribbonEffZoomOutBottom',
  outSlightly: 'ribbonEffZoomOutSlightly',
  outCenter: 'ribbonEffZoomOutCenter',
  inBottom: 'ribbonEffZoomInBottom',
  objectCenter: 'ribbonEffObjectCenter',
  slideCenter: 'ribbonEffSlideCenter',
  both: 'ribbonEffBoth',
  tiny: 'ribbonEffTiny',
  smaller: 'ribbonEffSmaller',
  larger: 'ribbonEffLarger',
  huge: 'ribbonEffHuge',
  clockwise: 'ribbonTransClockwise',
  counterclockwise: 'ribbonTransCounterclockwise',
  quarter: 'ribbonEffQuarterSpin',
  half: 'ribbonEffHalfSpin',
  full: 'ribbonEffFullSpin',
  two: 'ribbonEffTwoSpins',
}

/** Float In and Float Out: each direction is a preset of its own, [Float Up, Float Down]. */
const FLOAT: ReadonlyArray<readonly [AnimEffectKind, AnimEffectKind]> = [
  ['ascend', 'descend'],
  ['descendOut', 'ascendOut'],
]

/** The gallery entry an effect shows as: a direction that is its own preset is the entry's option. */
export function animGalleryKindOf(effect: AnimEffectKind): AnimEffectKind {
  if (effect === 'wipeDown') return 'wipe'
  if (effect === 'descend') return 'ascend'
  if (effect === 'descendOut') return 'ascendOut'
  return effect
}

type Subject = Pick<AnimationItem, 'effect' | 'direction' | 'variant'>

/** The option lists of an effect in PowerPoint's order, the choice it is on marked; none for Sequence-only effects. */
export function animOptionGroups(item: Subject): AnimOptionGroup[] {
  const { effect } = item
  const sides = animDirectionsOf(effect)
  if (sides.length) {
    const on = animDirectionOf(item)
    return [
      {
        id: 'direction',
        title: TITLE.direction,
        rows: sides.map((side) => ({
          id: side,
          label: sideLabel(effect, side),
          active: side === on,
          patch: { direction: side },
        })),
      },
    ]
  }
  const float = FLOAT.find((pair) => pair.includes(effect))
  if (float) {
    return [
      {
        id: 'direction',
        title: TITLE.direction,
        rows: float.map((kind, i) => ({
          id: i === 0 ? 'floatUp' : 'floatDown',
          label: i === 0 ? 'ribbonEffFloatUp' : 'ribbonEffFloatDown',
          active: kind === effect,
          patch: { effect: kind },
        })),
      },
    ]
  }
  const picks = animOptionPicks(effect, item.variant)
  return animOptionSections(effect).map((s) => ({
    id: s.id,
    title: TITLE[s.id],
    rows: s.choices.map((choice) => {
      const label =
        s.id === 'direction' && choice in TO_LABEL
          ? sideLabel(effect, choice as AnimDirection)
          : CHOICE_LABEL[choice]
      return {
        id: choice,
        ...(label ? { label } : { text: `${choice}%` }),
        active: picks[s.id] === choice,
        patch: { variant: animVariantOf(effect, { ...picks, [s.id]: choice }) ?? null },
      }
    }),
  }))
}
