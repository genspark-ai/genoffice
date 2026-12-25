import {
  MAX_CARDS,
  MIN_CARDS,
  STRIP_GAP,
  STYLE_CARD,
  STYLE_FRAME,
} from '@genoffice/ui/ribbon-metrics'
import { canTake, FIT_ATTR } from '@genoffice/ui/ribbon-group-fit'
import { wrapBigCaptions } from './ribbon-caption-wrap'

/**
 * The ribbon stays usable in a narrow window by giving up captions, never
 * commands, in Word's order:
 *
 * 1. Spacing goes first: the cells between groups shrink to their minimum (CSS,
 *    see .ribbon-sep), then the band goes tight (BAND_TIGHT): narrower icon
 *    buttons, gaps and paddings. Where everything fits it is never set.
 * 2. Small controls lose their captions. A row of buttons first folds into a
 *    stack of small captioned controls (`data-wide`), then a stack shows icons
 *    alone (`data-collapse`). The ranks on those attributes are Word's own
 *    table, one number space per tab; stacks without a rank go from the right,
 *    after the ranks below UNRANKED.
 * 3. The cells between groups squeeze to their narrowest (BAND_SNUG): the last
 *    room spacing can give before any big caption has to go.
 * 4. Groups fold into one button each, named after the group, from the right
 *    (@genoffice/ui RibbonGroup), as Word's do. A big glyph never loses its
 *    caption.
 *
 * The style cards on Home come and go before all of this (styleCardRoom). A
 * band that still does not fit scrolls sideways, with an arrow at the edge
 * that hides commands (@genoffice/ui RibbonEdgeScroll).
 */

const WIDE = 'rb-col-wide'
const TIGHT = 'rb-col-tight'
const BAND_TIGHT = 'rb-band-tight'
const BAND_SNUG = 'rb-band-snug'
const WIDE_CAPTION = `.${WIDE} .rb-small-label`
const UNRANKED = 1000
const fitted = new WeakMap<HTMLElement, string>()

export interface FitStep {
  el: HTMLElement
  to: 'stack' | 'icons'
}

/** the steps down the ladder in the order they are taken */
export function fitSteps(els: HTMLElement[]): FitStep[] {
  const rank = (value: string | undefined) => Number(value ?? UNRANKED)
  // at one rank: buttons to stacks, then captions to icons
  const weight = { stack: 0, icons: 1 }
  return els
    .flatMap((el, index): (FitStep & { index: number; at: number })[] => {
      const { wide, collapse } = el.dataset
      // a stack has to be a stack before it can lose its captions
      const icons = {
        el,
        to: 'icons' as const,
        index,
        at: Math.max(wide ? rank(wide) : -Infinity, rank(collapse)),
      }
      // one rank for both: Word takes these buttons straight to icons
      return wide && wide !== collapse
        ? [{ el, to: 'stack', index, at: rank(wide) }, icons]
        : [icons]
    })
    .sort((a, b) => a.at - b.at || weight[a.to] - weight[b.to] || b.index - a.index)
    .map(({ el, to }) => ({ el, to }))
}

export function fitRibbon(body: HTMLElement): void {
  // in document order, which is what "from the right" is counted in
  // a check box without its name says nothing: those columns only ever fold with their group
  const stacks = [...body.querySelectorAll<HTMLElement>('.rb-col:not(.rb-check-col)')].filter(
    (el) => el.querySelector('.rb-small-label'),
  )
  const groups = [...body.querySelectorAll<HTMLElement>('.ribbon-group[data-ribbon-group]')]
  // the compact ribbon has no captions to give up
  const compact = !!body.closest('.ribbon-compact')
  const state = `${body.clientWidth}|${compact}|${stacks.length}|${groups.length}|${body.textContent?.length}`
  if (fitted.get(body) === state) return
  fitted.set(body, state)
  const captions = (stack: HTMLElement) => stack.querySelectorAll<HTMLElement>('.rb-small-label')
  for (const stack of stacks) {
    stack.classList.remove(TIGHT)
    stack.classList.toggle(WIDE, !compact && !!stack.dataset.wide)
    if (compact) for (const caption of captions(stack)) caption.style.maxWidth = ''
  }
  for (const group of groups) group.removeAttribute(FIT_ATTR)
  body.classList.remove(BAND_TIGHT, BAND_SNUG)
  if (compact) return
  wrapBigCaptions(body, WIDE_CAPTION)
  // spacing before captions: tight metrics often make room for every caption
  if (body.scrollWidth > body.clientWidth) body.classList.add(BAND_TIGHT)
  const fits = () => body.scrollWidth <= body.clientWidth
  for (const { el, to } of fitSteps(stacks)) {
    if (fits()) return
    el.classList.remove(WIDE)
    if (to === 'icons') el.classList.add(TIGHT)
    for (const caption of captions(el)) caption.style.maxWidth = ''
  }
  if (fits()) return
  body.classList.add(BAND_SNUG)
  // Word keeps Styles in the open longest
  const last = (group: HTMLElement) => Number(group.matches('.ribbon-group-styles'))
  for (const group of groups.reverse().sort((a, b) => last(a) - last(b))) {
    if (fits()) return
    if (!canTake(group, 'fold')) continue
    const width = group.offsetWidth
    group.setAttribute(FIT_ATTR, 'fold')
    if (group.offsetWidth >= width) group.removeAttribute(FIT_ATTR)
  }
}

/**
 * How many style cards fit in place of the Styles button without making the ribbon
 * scroll; null when the tab showing has no Styles group to measure.
 */
export function styleCardRoom(body: HTMLElement): number | null {
  const anchor = body.querySelector<HTMLElement>('.style-gallery-wrap')
  if (!anchor) return null
  if (body.closest('.ribbon-compact') || body.querySelector(`.${TIGHT}, [${FIT_ATTR}]`)) return 0
  const last = [...body.querySelectorAll<HTMLElement>('.ribbon-group')].at(-1)
  if (!last) return 0
  // measured along the reading direction: in a right-to-left UI the groups run from the right
  const rtl = getComputedStyle(body).direction === 'rtl'
  const start = (el: Element) => {
    const box = el.getBoundingClientRect()
    return rtl ? -box.right : box.left
  }
  const end = (el: Element) => {
    const box = el.getBoundingClientRect()
    return rtl ? -box.left : box.right
  }
  // what the cards take is how far they push the Styles button: strip, margin and gap alike
  const strip = anchor.querySelector<HTMLElement>('.style-gallery-inline')
  const shown = strip ? end(strip) - start(strip) + STRIP_GAP : 0
  // the framed cards stand in for the Styles button (its ⌄ hangs below the frame)
  const button = anchor.querySelector<HTMLElement>('.rb-styles-gallery')
  const swapped = strip || !button ? 0 : button.getBoundingClientRect().width + STRIP_GAP
  const padding = parseFloat(getComputedStyle(body).paddingInlineEnd) || 0
  // the cells between groups stretch into spare room and give it all back before
  // anything overflows, so what they have taken beyond their minimum is still free
  const stretch = [...body.querySelectorAll<HTMLElement>(':scope > .ribbon-sep')].reduce(
    (sum, sep) => {
      const least = parseFloat(getComputedStyle(sep).minWidth)
      return least > 0 ? sum + Math.max(0, sep.getBoundingClientRect().width - least) : sum
    },
    0,
  )
  const used = end(last) - start(body) + padding - shown - swapped - stretch
  const cards = Math.floor((body.clientWidth - used - 4 - STYLE_FRAME - STRIP_GAP) / STYLE_CARD)
  return cards < MIN_CARDS ? 0 : Math.min(MAX_CARDS, cards)
}
