/**
 * Motion for collapsing and expanding the ribbon.
 *
 * The new state is final at once; afterwards everything is eased from where it
 * was drawn, as one movement: one duration and one curve that sets off at once
 * and lands softly, no overshoot and no stagger. The ribbon's height leads the
 * document below, the band fades with it, and the tab row slides over in one
 * piece. The Genspark entry stands still: it fades in where it belongs once the
 * row has cleared the place.
 *
 * A toggle during the motion starts from what is drawn at that moment.
 */
const MOTION_ID = 'ribbon-collapse-motion'
const TIMING = { id: MOTION_ID, duration: 220, easing: 'cubic-bezier(0.22, 1, 0.36, 1)' }
/** how far the band's cards travel while they fade */
const BAND_SHIFT = 6
/** how much of the row's way is behind it when the Genspark entry starts to show */
const ENTRY_FROM = 0.6
/** root attribute while the motion runs: clips the band, and keeps it drawn while it closes */
const MOVING = 'data-ribbon-moving'

export interface RibbonSnapshot {
  readonly height: number
  readonly compact: boolean
  readonly lefts: ReadonlyMap<Element, number>
}

const rowItems = (root: HTMLElement): HTMLElement[] => [
  ...root.querySelectorAll<HTMLElement>('.ribbon-tabs > *'),
]

/** what is drawn before a toggle; null where it should not (or cannot) be animated */
export function snapshotRibbon(root: HTMLElement | null): RibbonSnapshot | null {
  if (!root || typeof root.animate !== 'function') return null
  if (matchMedia('(prefers-reduced-motion: reduce)').matches) return null
  return {
    height: root.getBoundingClientRect().height,
    compact: root.classList.contains('ribbon-compact'),
    lefts: new Map(rowItems(root).map((el) => [el, el.getBoundingClientRect().left])),
  }
}

/** ease the ribbon from the snapshot to its present state */
export function playRibbonMotion(
  root: HTMLElement,
  from: RibbonSnapshot,
  collapsed: boolean,
): void {
  for (const a of root.getAnimations({ subtree: true })) if (a.id === MOTION_ID) a.cancel()
  root.removeAttribute(MOVING)
  const height = root.getBoundingClientRect().height
  if (Math.abs(height - from.height) < 1) return
  const lefts = rowItems(root).map((el) => [el, el.getBoundingClientRect().left] as const)

  // a compact band has already lost its compact look: only the edge closes over it
  root.setAttribute(MOVING, !collapsed ? 'opening' : from.compact ? 'closing-compact' : 'closing')
  const edge = root.animate([{ height: `${from.height}px` }, { height: `${height}px` }], TIMING)
  edge.onfinish = () => root.removeAttribute(MOVING)

  const away = { opacity: 0, transform: `translateY(${-BAND_SHIFT}px)` }
  const there = { opacity: 1, transform: 'none' }
  for (const card of root.querySelectorAll(
    ':scope > .ribbon-ai-card, :scope > [data-ribbon-body]',
  )) {
    card.animate(collapsed ? [there, away] : [away, there], TIMING)
  }

  for (const [el, left] of lefts) {
    const was = from.lefts.get(el)
    if (was === undefined) {
      if (el.classList.contains('ribbon-ai-btn'))
        el.animate([{ opacity: 0 }, { opacity: 0, offset: ENTRY_FROM }, { opacity: 1 }], TIMING)
    } else if (Math.abs(was - left) >= 0.5) {
      el.animate([{ transform: `translateX(${was - left}px)` }, { transform: 'none' }], TIMING)
    }
  }
}
