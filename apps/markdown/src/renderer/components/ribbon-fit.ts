/// The band gives up room in a narrow window in the order the Docs and Sheets
/// ribbons do, one step at a time and only once it would otherwise scroll:
///
/// 1. The band goes tight (TIGHT_CLASS): narrower padding, gaps and icon
///    buttons. Where everything fits it is never set.
/// 2. The small buttons give up their captions, all of them at once
///    (SMALL_BARE_CLASS): the secondary commands go bare before a primary one
///    does.
/// 3. The cells between groups squeeze to their narrowest (SNUG_CLASS): the
///    last room spacing can give before a big caption has to go.
/// 4. The big buttons give up their captions, all of them at once
///    (CAPTIONLESS_CLASS), so the band never shows some with a caption and
///    some without. Every one of them carries `data-tip`, so its name still
///    shows on hover, and the caption stays in the accessibility tree.
///
/// A band that still does not fit scrolls sideways, with an arrow at the edge
/// that hides commands (@genoffice/ui RibbonEdgeScroll).
/// Widen the window and every step undoes.

import { withRibbonMotion, type RibbonMotionSpec } from '@genoffice/ui/ribbon-fit-motion'

export const TIGHT_CLASS = 'ribbon-tight'
export const SMALL_BARE_CLASS = 'ribbon-small-bare'
export const SNUG_CLASS = 'ribbon-snug'
export const CAPTIONLESS_CLASS = 'ribbon-captionless'

/** the steps in the order they are taken */
const LADDER = [TIGHT_CLASS, SMALL_BARE_CLASS, SNUG_CLASS, CAPTIONLESS_CLASS] as const

interface FitBand {
  readonly scrollWidth: number
  readonly clientWidth: number
  readonly classList: Pick<DOMTokenList, 'add' | 'remove'>
}

export interface FitResult {
  /** the tight metrics are on */
  readonly tight: boolean
  /** the small buttons show no captions */
  readonly smallBare: boolean
  /** the cells between groups are at their narrowest */
  readonly snug: boolean
  /** the big buttons show no captions */
  readonly captionless: boolean
}

function overflows(band: FitBand): boolean {
  // 1px slack: a fractional interface zoom rounds scrollWidth up
  return band.scrollWidth > band.clientWidth + 1
}

/**
 * Fit the band. It starts from the untouched band every time, so the outcome
 * depends on the width alone: a wider window gets its captions and spacing
 * back, and a width at a threshold cannot flip between two states. The class
 * changes and the width reads all happen before the next paint.
 */
export function fitRibbon(band: FitBand): FitResult {
  for (const step of LADDER) band.classList.remove(step)
  let taken = 0
  while (taken < LADDER.length && overflows(band)) band.classList.add(LADDER[taken++]!)
  return { tight: taken > 0, smallBare: taken > 1, snug: taken > 2, captionless: taken > 3 }
}

/** an open drop-down is anchored to its trigger: a trigger holding one does not slide */
const POPOVERS = '.gs-dd-pop, .rb-link-pop, .md-theme-menu'

const MOTION: RibbonMotionSpec = {
  parts: `.ribbon-group-items > :not(:has(${POPOVERS}))`,
  // every step is a class on the band itself, which the motion already reads
  steps: ':not(*)',
  captions: '.rb-big > span:not(.rb-big-icon), .rb-small > .rb-small-label',
  skip: POPOVERS,
}

/**
 * Keep the band under `root` (the ribbon element) fitted: on resize (window,
 * interface scale), when its content changes (source mode and the source view
 * add and remove groups, the block-style field follows the caret, a new
 * interface language redraws every caption), when the ribbon is collapsed or
 * expanded (the root's own class), and once the web fonts have loaded. Two
 * mutation observers, not one: watching class changes across the subtree
 * would catch fitRibbon's own toggles and loop.
 */
export function installRibbonFit(root: HTMLElement): () => void {
  // no layout to fit in a test DOM
  if (typeof ResizeObserver === 'undefined' || typeof MutationObserver === 'undefined') {
    return () => {}
  }
  let frame = 0
  /** bands last seen without a width */
  const hidden = new WeakSet<HTMLElement>()
  const run = (): void => {
    frame = 0
    for (const band of root.querySelectorAll<HTMLElement>('[data-ribbon-body]')) {
      // a collapsed ribbon has no width to measure: the band keeps the steps it
      // had, and is fitted again when it comes back
      if (band.clientWidth === 0) {
        hidden.add(band)
        continue
      }
      // a band that just came back had nothing on screen to slide from
      if (hidden.delete(band)) fitRibbon(band)
      // a step slides the controls to their new places instead of jumping them there
      else withRibbonMotion(band, MOTION, () => fitRibbon(band))
    }
  }
  const schedule = (): void => {
    if (!frame) frame = requestAnimationFrame(run)
  }
  const resize = new ResizeObserver(schedule)
  resize.observe(root)
  const content = new MutationObserver(schedule)
  content.observe(root, { childList: true, subtree: true, characterData: true })
  const collapse = new MutationObserver(schedule)
  collapse.observe(root, { attributes: true, attributeFilter: ['class'] })
  void document.fonts?.ready.then(schedule)
  schedule()
  return () => {
    resize.disconnect()
    content.disconnect()
    collapse.disconnect()
    if (frame) cancelAnimationFrame(frame)
  }
}
