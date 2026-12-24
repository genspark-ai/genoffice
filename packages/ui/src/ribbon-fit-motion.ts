/**
 * Motion for a ribbon band that re-fits itself to the window.
 *
 * A fit step (captions hiding or coming back, the band going tight, a group
 * dropping to icons) changes many widths at once, and everything to the right
 * of them lands in a new place within one frame. Left alone that reads as a
 * jump. Here the controls slide from where they were to where they now are,
 * and captions that come back fade in.
 *
 * It is a FLIP animation: the fit runs as before and its result is final at
 * once, so its own measurements never see a half-way layout. Only afterwards
 * each control that moved is drawn back at its old place with a transform and
 * released. Transforms do not touch the layout the fit measures, but they do
 * widen what a scrolling band reports while they run, so anything else that
 * reads the band's scroll width should wait for `ribbonMotionRunning` to turn
 * false (RibbonEdgeScroll does).
 *
 * It is meant to be barely noticed: a short slide that eases into place and a
 * short fade, no overshoot, and it never holds the band back: a slide keeps
 * its own clock while the window goes on changing, so it is over a fraction of
 * a second after the step that started it, however long the drag lasts.
 * Nothing moves unless the band's width changed and with it the fit state:
 * while a window is dragged within one state the band tracks the edge exactly,
 * as it always did, and a tab switch or a new selection redraws at once.
 */

/** what a band's fit state and moving parts are, in selectors */
export interface RibbonMotionSpec {
  /** the controls that slide; one nested in another is carried by the outer one */
  readonly parts: string
  /** elements whose presence marks a fit step (with the band's own classes) */
  readonly steps: string
  /** captions that fade in when a step gives them back */
  readonly captions: string
  /** subtrees left alone: open drop-downs and panels anchored to the band */
  readonly skip: string
}

const MOTION_ID = 'ribbon-fit-motion'
/** short enough to be over before the next step of a dragged window edge */
const DURATION = 130
/** the width each band had when it was last fitted */
const widths = new WeakMap<Element, number>()
/** decelerates into place without a long tail: a tail is what reads as dragging behind */
const EASING = 'cubic-bezier(0.25, 0.46, 0.45, 0.94)'
/** a control that moved less than this is where it was, to the eye */
const MIN_SHIFT = 0.5

type Animated = Element & {
  getAnimations?: (options?: { subtree?: boolean }) => Animation[]
}

function running(band: Animated): Animation[] {
  return (band.getAnimations?.({ subtree: true }) ?? []).filter((a) => a.id === MOTION_ID)
}

/** true while controls of this band are still sliding to their places */
export function ribbonMotionRunning(band: Element): boolean {
  return running(band).length > 0
}

function reducedMotion(): boolean {
  return typeof matchMedia === 'function' && matchMedia('(prefers-reduced-motion: reduce)').matches
}

/**
 * Run `fit` on the band and animate what it moved. Without the Web Animations
 * API (a test DOM) or with reduced motion asked for, it only runs `fit`.
 */
export function withRibbonMotion(band: HTMLElement, spec: RibbonMotionSpec, fit: () => void): void {
  if (typeof band.getAnimations !== 'function' || reducedMotion()) {
    fit()
    return
  }
  const width = band.clientWidth
  const resized = widths.has(band) && widths.get(band) !== width
  widths.set(band, width)
  const midway = running(band)
  // only a new width takes a fit step worth easing; a slide under way is carried on
  if (!resized && midway.length === 0) {
    fit()
    return
  }
  const state = (): string =>
    `${band.className}|${[...band.querySelectorAll(spec.steps)].map((el) => `${el.className}:${el.getAttribute('data-fit') ?? ''}`).join(',')}`
  const parts = [...band.querySelectorAll<HTMLElement>(spec.parts)].filter(
    (el) => !el.closest(spec.skip) && !el.parentElement?.closest(spec.parts),
  )
  // where each control is drawn now, a slide in progress included
  // (one hidden in a folded group is nowhere, and has no place to slide from)
  const from = new Map(
    parts
      .map((el) => [el, el.getBoundingClientRect()] as const)
      .filter(([, box]) => box.width > 0)
      .map(([el, box]) => [el, box.left]),
  )
  const shown = new Set(
    [...band.querySelectorAll<HTMLElement>(spec.captions)].filter(
      (el) => el.getBoundingClientRect().width > 2,
    ),
  )
  const was = state()
  // The fit must measure the layout itself, not controls still on their way, so
  // a slide under way is taken to its end for the measuring and put back after.
  // Cancelling and starting it over on every frame of a dragged window edge
  // kept the controls in flight for as long as the hand moved.
  const clocks = midway.map((animation) => animation.currentTime)
  for (const animation of midway) animation.finish()
  fit()
  if (was === state()) {
    // no new step: the slide carries on from where it was, on its own clock
    midway.forEach((animation, i) => {
      animation.currentTime = clocks[i] ?? null
      animation.play()
    })
    return
  }
  for (const animation of midway) animation.cancel()
  for (const [el, left] of from) {
    if (!el.isConnected) continue
    const box = el.getBoundingClientRect()
    if (box.width === 0) continue
    const shift = left - box.left
    if (Math.abs(shift) < MIN_SHIFT) continue
    el.animate([{ transform: `translateX(${shift}px)` }, { transform: 'none' }], {
      id: MOTION_ID,
      duration: DURATION,
      easing: EASING,
    })
  }
  for (const caption of band.querySelectorAll<HTMLElement>(spec.captions)) {
    if (shown.has(caption) || caption.getBoundingClientRect().width <= 2) continue
    caption.animate([{ opacity: 0 }, { opacity: 1 }], {
      id: MOTION_ID,
      duration: DURATION,
      easing: 'ease-out',
    })
  }
}
