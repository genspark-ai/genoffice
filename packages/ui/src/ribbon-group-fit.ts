/**
 * How a ribbon band gives up room in a narrow window, measured from Word,
 * Excel and PowerPoint for Mac (2000px down to 700px). Nothing changes while
 * the band fits. Once it would scroll, galleries show fewer cards, then spacing
 * gives (the band classes),
 * then one group at a time takes one step at a time, only until the band fits:
 *
 * - `rows`: the group's secondary big buttons (`data-fit-row`) become small
 *   ones, two or three to a column, the name beside the glyph.
 * - `icons`: those small buttons keep only their glyphs (never a lone one).
 * - `fold`: the group becomes one big button named after it that drops the
 *   whole group down (RibbonGroup).
 *
 * A big glyph never loses its caption. A band with nothing left to give
 * scrolls under its edge arrows.
 *
 * The step lives in an attribute, not a class: React rewrites className when a
 * group renders again and would wipe it.
 */

import { withRibbonMotion, type RibbonMotionSpec } from './ribbon-fit-motion'

export type RibbonFitStep = 'rows' | 'icons' | 'fold'
export type RibbonFitOrder = readonly (readonly [group: string, step: RibbonFitStep])[]

const STEPS: readonly RibbonFitStep[] = ['rows', 'icons', 'fold']

/** every group takes a step before any takes the next, in the order given */
export function fitOrder(...groups: string[]): RibbonFitOrder {
  return STEPS.flatMap((step) => groups.map((group) => [group, step] as const))
}

export const FIT_ATTR = 'data-fit'
/** how many small rows a column holds: two are spaced apart, three are packed */
export const FIT_ROWS_ATTR = 'data-fit-rows'
/** on a gallery card the band has no room for */
export const FIT_HIDDEN_ATTR = 'data-fit-hidden'
/** on a group that must stay in the open for now (redactions waiting to be applied) */
export const FIT_KEEP_ATTR = 'data-fit-keep'

const GROUPS = ':scope > .ribbon-group[data-ribbon-group]'
const CONTENT = ':scope > .ribbon-group-items'

export interface RibbonFitOptions {
  /** the tab's own order; what it leaves out follows, rightmost group first */
  readonly order?: RibbonFitOrder
  /** classes on the band that take room out of its spacing, in order */
  readonly spacing?: readonly string[]
  /** the compact density has no captions to give: it takes no step */
  readonly compact?: boolean
}

function overflows(band: HTMLElement): boolean {
  // 1px slack: a fractional interface zoom rounds scrollWidth up
  return band.scrollWidth > band.clientWidth + 1
}

/** a split button or a drop-down is one command; a stack, a row or a gallery is what it holds */
function commandCount(group: HTMLElement): number {
  return [...(group.querySelector(CONTENT)?.children ?? [])].reduce((sum, el) => {
    if (el.matches('button, .rb-big-split, [class*="-wrap"]')) return sum + 1
    return sum + Math.max(1, el.querySelectorAll('button, input').length)
  }, 0)
}

/**
 * A gallery on the band (`data-fit-gallery`, its value the fewest cards worth
 * showing) gives up cards before anything else shrinks, one at a time from the
 * end, the longest gallery first. The card in force stays.
 */
function fitGalleries(band: HTMLElement): void {
  const galleries = [...band.querySelectorAll<HTMLElement>('[data-fit-gallery]')].map((el) => ({
    least: Number(el.dataset.fitGallery) || 1,
    cards: [...el.children],
  }))
  for (const { cards } of galleries) for (const card of cards) card.removeAttribute(FIT_HIDDEN_ATTR)
  while (overflows(band)) {
    const longest = galleries
      .filter(({ cards, least }) => cards.length > least)
      .sort((a, b) => b.cards.length - a.cards.length)[0]
    if (!longest) return
    const last = longest.cards.length - 1
    const at = longest.cards[last]?.classList.contains('active') ? last - 1 : last
    longest.cards.splice(at, 1)[0]?.setAttribute(FIT_HIDDEN_ATTR, '')
  }
}

export function canTake(group: HTMLElement, step: RibbonFitStep): boolean {
  if (step === 'fold') {
    // folding a single command would put a menu in front of that one button
    return !group.hasAttribute(FIT_KEEP_ATTR) && commandCount(group) > 1
  }
  const rows = group.querySelectorAll(`${CONTENT} > [data-fit-row]`).length
  if (step === 'rows') return rows > 0
  // one small row alone keeps its name, as in PowerPoint: a lone bare glyph reads as a stray
  return rows > 1 || group.querySelector(`${CONTENT} .rb-small > span`) !== null
}

/**
 * Fit one band. It starts from the untouched band every time, so the outcome
 * depends on the width and the content alone and a wider window gives every
 * step back. All of it happens before the next paint.
 */
export function fitRibbonGroups(band: HTMLElement, options: RibbonFitOptions = {}): void {
  const spacing = options.spacing ?? []
  const groups = [...band.querySelectorAll<HTMLElement>(GROUPS)]
  for (const name of spacing) band.classList.remove(name)
  for (const group of groups) {
    group.removeAttribute(FIT_ATTR)
    const rows = group.querySelectorAll(`${CONTENT} > [data-fit-row]`).length
    if (rows)
      group.setAttribute(FIT_ROWS_ATTR, rows === 1 ? '1' : rows % 3 === 0 || rows > 4 ? '3' : '2')
    else group.removeAttribute(FIT_ROWS_ATTR)
  }
  fitGalleries(band)
  if (options.compact) return
  for (const name of spacing) {
    if (!overflows(band)) return
    band.classList.add(name)
  }
  const take = (group: HTMLElement, step: RibbonFitStep): void => {
    const was = group.getAttribute(FIT_ATTR)
    if (was && STEPS.indexOf(was as RibbonFitStep) >= STEPS.indexOf(step)) return
    if (!canTake(group, step)) return
    const width = group.offsetWidth
    group.setAttribute(FIT_ATTR, step)
    if (group.offsetWidth < width) return
    // a step that makes no room (a short group under a long name) is not taken
    if (was) group.setAttribute(FIT_ATTR, was)
    else group.removeAttribute(FIT_ATTR)
  }
  const byId = new Map(groups.map((group) => [group.dataset.ribbonGroup, group]))
  for (const [id, step] of options.order ?? []) {
    if (!overflows(band)) return
    const group = byId.get(id)
    if (group) take(group, step)
  }
  for (const step of STEPS) {
    for (const group of [...groups].reverse()) {
      if (!overflows(band)) return
      take(group, step)
    }
  }
}

export interface RibbonFitInstall {
  /** each tab's order, by the band's `data-ribbon-body` value */
  readonly orders?: Readonly<Record<string, RibbonFitOrder>>
  readonly spacing?: readonly string[]
  /** drop-downs anchored to the band: a control holding an open one does not slide */
  readonly popovers: string
}

/**
 * Keep the band under `root` (the ribbon element) fitted: on resize, when its
 * content changes (tabs, document state, language), on density changes and
 * collapse (the root's own class), and once the web fonts have loaded.
 */
export function installRibbonGroupFit(root: HTMLElement, install: RibbonFitInstall): () => void {
  // no layout to fit in a test DOM
  if (typeof ResizeObserver === 'undefined' || typeof MutationObserver === 'undefined') {
    return () => {}
  }
  const motion: RibbonMotionSpec = {
    parts: `.ribbon-group-items > :not(:has(${install.popovers})), .rb-group-fold`,
    steps: `[${FIT_ATTR}]`,
    captions: '.rb-big > span:not(.rb-big-icon), .rb-small > span',
    skip: `${install.popovers}, [data-group-open]`,
  }
  let frame = 0
  /** bands last seen without a width */
  const hidden = new WeakSet<HTMLElement>()
  const run = (): void => {
    frame = 0
    const compact = root.classList.contains('ribbon-compact')
    for (const band of root.querySelectorAll<HTMLElement>('[data-ribbon-body]')) {
      // a collapsed ribbon has no width to measure: it is fitted when it comes back
      if (band.clientWidth === 0) {
        hidden.add(band)
        continue
      }
      const order = install.orders?.[band.dataset.ribbonBody ?? '']
      const fit = (): void =>
        fitRibbonGroups(band, {
          compact,
          ...(order && { order }),
          ...(install.spacing && { spacing: install.spacing }),
        })
      // a band that just came back had nothing on screen to slide from
      if (hidden.delete(band)) fit()
      else withRibbonMotion(band, motion, fit)
    }
  }
  const schedule = (): void => {
    if (!frame) frame = requestAnimationFrame(run)
  }
  const resize = new ResizeObserver(schedule)
  resize.observe(root)
  const content = new MutationObserver(schedule)
  content.observe(root, { childList: true, subtree: true, characterData: true })
  // the root's own class only: across the subtree it would catch the fit's own changes and loop
  const density = new MutationObserver(schedule)
  density.observe(root, { attributes: true, attributeFilter: ['class'] })
  void document.fonts?.ready.then(schedule)
  schedule()
  return () => {
    resize.disconnect()
    content.disconnect()
    density.disconnect()
    if (frame) cancelAnimationFrame(frame)
  }
}
