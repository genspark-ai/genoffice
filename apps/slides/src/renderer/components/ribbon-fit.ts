/**
 * The ribbon stays usable in a narrow window by giving up room in the order
 * the Docs and Sheets ribbons do, never commands. Nothing is touched while the
 * band fits; once it would overflow:
 *
 * 1. The band goes tight (BAND_TIGHT): narrower paddings, gaps and icon
 *    buttons.
 * 2. Small buttons lose their labels. Each tab has its own list of steps,
 *    taken one at a time; a step acts on one group:
 *    - `icons`: its small rows keep only their icons.
 *    - `rows`: its tall buttons marked `data-fit-row` become small labelled
 *      rows, three to a column; the unmarked ones stay tall (Insert >
 *      Illustrations keeps Shapes and Icons, stacks 3D Models / SmartArt /
 *      Chart).
 *    - `stack`: `rows` without the labels, a column of small icons.
 * 3. The cells between groups squeeze to their narrowest (BAND_SNUG): the
 *    last room spacing can give before any big caption has to go.
 * 4. The big buttons give up their captions, all of them at once
 *    (BAND_CAPTIONLESS), so a band never shows some big buttons with a caption
 *    and some without.
 *
 * A band that still does not fit scrolls sideways, with an arrow at the edge
 * that hides commands (@genoffice/ui RibbonEdgeScroll). No group folds into a
 * menu button and no control leaves the band. Every step is CSS behind a
 * class on the band or the group's `data-rbfit` attribute, so the whole ladder
 * is tried and measured before the frame paints, and the outcome depends on
 * the band's width alone: widen the window and every step undoes.
 */

export type FitKind = 'icons' | 'rows' | 'stack'

/** one small-label step: the group it acts on and what it does there */
export type FitStep = readonly [group: string, kind: FitKind]

export const FIT_ATTR = 'data-rbfit'
export const BAND_TIGHT = 'rb-band-tight'
export const BAND_SNUG = 'rb-band-snug'
export const BAND_CAPTIONLESS = 'rb-band-captionless'

/**
 * The `data-rbfit` value of every group the steps touch once the first
 * `level` of them are taken: its steps, space separated, or null for a group
 * that has taken none yet.
 */
export function fitAttrs(steps: readonly FitStep[], level: number): Map<string, string | null> {
  const kinds = new Map<string, Set<FitKind>>()
  for (const [group] of steps) kinds.set(group, new Set())
  for (const [group, kind] of steps.slice(0, level)) kinds.get(group)!.add(kind)
  const attrs = new Map<string, string | null>()
  for (const [group, set] of kinds) {
    const value = new Set<string>()
    if (set.has('rows') || set.has('stack')) value.add('rows')
    if (set.has('icons') || set.has('stack')) value.add('icons')
    attrs.set(group, value.size ? [...value].join(' ') : null)
  }
  return attrs
}

interface FitGroup {
  setAttribute(name: string, value: string): void
  removeAttribute(name: string): void
}

/** what fitRibbon needs of the band element */
export interface FitBand {
  readonly scrollWidth: number
  readonly clientWidth: number
  readonly classList: Pick<DOMTokenList, 'add' | 'remove'>
  querySelector(selector: string): FitGroup | null
  querySelectorAll(selector: string): ArrayLike<FitGroup>
}

export interface FitResult {
  /** the tight metrics are on */
  readonly tight: boolean
  /** how many of the tab's small-label steps are taken */
  readonly steps: number
  /** the cells between groups are at their narrowest */
  readonly snug: boolean
  /** the big buttons show no captions */
  readonly captionless: boolean
}

const UNTOUCHED: FitResult = { tight: false, steps: 0, snug: false, captionless: false }

function overflows(band: FitBand): boolean {
  // 1px slack: a fractional interface zoom rounds scrollWidth up
  return band.scrollWidth > band.clientWidth + 1
}

/**
 * Fit one band. Starts from the untouched band, so a wider window gets its
 * metrics and labels back, and stops at the first rung that fits. The compact
 * band is icons only and has nothing to give up: it is left untouched and
 * scrolls. The class changes and the width reads all happen before the next
 * paint, so nothing flickers.
 */
export function fitRibbon(band: FitBand, steps: readonly FitStep[], compact = false): FitResult {
  band.classList.remove(BAND_TIGHT, BAND_SNUG, BAND_CAPTIONLESS)
  // a group element can outlive its tab: clear what another tab's steps left on it
  for (const group of Array.from(band.querySelectorAll(`[${FIT_ATTR}]`)))
    group.removeAttribute(FIT_ATTR)
  if (compact || !overflows(band)) return UNTOUCHED
  band.classList.add(BAND_TIGHT)
  let taken = 0
  while (taken < steps.length && overflows(band)) {
    taken += 1
    for (const [group, value] of fitAttrs(steps, taken)) {
      // a group the tab is not showing has no step to take
      const el = band.querySelector(`[data-rbgroup="${group}"]`)
      if (!el) continue
      if (value) el.setAttribute(FIT_ATTR, value)
      else el.removeAttribute(FIT_ATTR)
    }
  }
  const snug = overflows(band)
  if (snug) band.classList.add(BAND_SNUG)
  const captionless = overflows(band)
  if (captionless) band.classList.add(BAND_CAPTIONLESS)
  return { tight: true, steps: taken, snug, captionless }
}
