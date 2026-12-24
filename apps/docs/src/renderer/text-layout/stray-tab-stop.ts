/**
 * Tab of a display-only stray line (the anchor paragraph's own text, rendered
 * as static DOM without the measuring tab-stop plugin). The emitter cannot
 * measure the text before the tab, so the rule decides from the stops alone.
 *
 * Word (probe 2026-11-07, TOC entries `title<tab>page` with a right stop 130
 * twips inside the column edge, on it, and 144 twips past it): the page number
 * ends on the stop whatever its width; a stop past the column edge is laid on
 * the edge; a title that passes the stop collapses the tab and the number
 * follows it, wrapping only when it would cross the edge.
 */
import type { TabStop } from '@genoffice/docx-engine'

export type StrayTabPlan =
  /** Chromium tab-size grid from the content edge: the first stop past the indent sizes it */
  | { kind: 'grid'; tabSizeTwips: number }
  /** one right/decimal stop: the text after the tab ends on the stop, clamped at the column edge */
  | { kind: 'right'; stopTwips: number }
  /** left stops, one per tab: the text before each tab is boxed out to its stop */
  | { kind: 'left'; widthsTwips: number[] }

/** narrowest advance a character of text takes (em): what the text before a tab at least covers */
const MIN_ADVANCE_EM = 0.2

/** a run that names no size is counted at this one (half-points), below any body text */
const UNSIZED_HALF_POINTS = 12

/** least width (twips) of the text before the first tab of the runs */
export function widthBeforeTabAtLeast(
  runs: ReadonlyArray<{ text: string; sizeHalfPoints?: number; charSpacingTwips?: number }>,
): number {
  let twips = 0
  for (const run of runs) {
    const at = run.text.indexOf('\t')
    const chars = [...(at < 0 ? run.text : run.text.slice(0, at))].length
    const em = (run.sizeHalfPoints ?? UNSIZED_HALF_POINTS) * 10
    twips += chars * Math.max(0, em * MIN_ADVANCE_EM + Math.min(0, run.charSpacingTwips ?? 0))
    if (at >= 0) break
  }
  return twips
}

/**
 * @param tabCount tab characters on the stray line (a right box can hold one segment)
 * @param passedTwips width the text before the tab is known to cover
 */
export function planStrayTab(
  stops: TabStop[],
  leftTwips: number,
  tabCount: number,
  firstLineTwips = 0,
  passedTwips = 0,
): StrayTabPlan {
  const usable = stops
    .filter((s) => s.val !== 'clear' && s.val !== 'bar' && !s.rel)
    .sort((a, b) => a.pos - b.pos)
  // the tab grid cannot place stops of uneven pitch
  const start = leftTwips + firstLineTwips
  if (tabCount > 1) {
    // a hanging indent is itself a stop
    const own = usable.filter((s) => s.pos > start)
    const line = (
      firstLineTwips < 0 && !own.some((s) => s.pos === leftTwips)
        ? [...own, { pos: leftTwips, val: 'left' } as TabStop]
        : own
    )
      .sort((a, b) => a.pos - b.pos)
      .slice(0, tabCount)
    const plain = (s: TabStop) => s.val === 'left' && (!s.leader || s.leader === 'none')
    if (tabCount > 0 && line.length === tabCount && line.every(plain))
      return { kind: 'left', widthsTwips: line.map((s, i) => s.pos - (line[i - 1]?.pos ?? start)) }
  }
  const next = usable.filter((s) => s.pos > leftTwips)[0]
  if (
    next &&
    tabCount === 1 &&
    (next.val === 'right' || next.val === 'decimal') &&
    (!next.leader || next.leader === 'none')
  )
    return { kind: 'right', stopTwips: next.pos }
  // a stop the text before the tab has passed is not where the tab goes
  const reach = usable.find((s) => s.pos > Math.max(leftTwips, start + passedTwips))
  return { kind: 'grid', tabSizeTwips: (reach?.pos ?? leftTwips + 720) - leftTwips }
}
