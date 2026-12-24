/// Adaptive ribbon in Excel's manner. Nothing changes while the band fits;
/// once it would scroll, the band goes tight (TIGHT_CLASS: narrower padding,
/// gaps and icon buttons), and then its groups shrink one step at a time,
/// stopping as soon as the band fits. A group has three steps:
///
/// - MEDIUM_CLASS: its tall buttons become small labelled rows, three to a
///   column (Excel's Cells: Insert / Delete / Format).
/// - ICONS_ONLY_CLASS: labelled buttons, rows and menu triggers keep only
///   their icons. Every affected control carries `data-tip`, so its name
///   still shows on hover.
/// - COLLAPSED_CLASS: the group folds into one button named after it, which
///   drops the whole group down as a popup (Excel's "Editing", "Font").
///
/// The order is Excel's own for each tab (ribbon-scaling.ts). If the band
/// still overflows once that list is spent, every group shrinks step by step,
/// rightmost first, and only when all are folded does the band scroll. Widen
/// the window and everything undoes. The compact density (⌥⌘K) has no room
/// for stacked rows, so there the rows step is skipped.

import { withRibbonMotion, type RibbonMotionSpec } from '@genoffice/ui/ribbon-fit-motion'

import { RIBBON_SCALING, type ScalingStep } from './ribbon-scaling'

export const TIGHT_CLASS = 'ribbon-tight'
export const MEDIUM_CLASS = 'ribbon-medium'
export const ICONS_ONLY_CLASS = 'icons-only'
export const COLLAPSED_CLASS = 'ribbon-collapsed'

/// the group's own tall buttons: not the Genspark entry, not the fold button
const TALL_BUTTONS = '.ribbon-tool.large:not(.ai-entry):not(.ribbon-group-fold)'

const STEPS = [MEDIUM_CLASS, ICONS_ONLY_CLASS, COLLAPSED_CLASS] as const
type Step = (typeof STEPS)[number]

interface FitClassList {
  readonly classList: Pick<DOMTokenList, 'add' | 'remove'>
}

interface FitGroup extends FitClassList {
  /// the group's label key (`data-group`), matched against the scaling order
  getAttribute?(name: string): string | null
  /// present on real DOM groups; used to find the tall buttons and count controls
  querySelectorAll?(selector: string): ArrayLike<unknown>
  /// present on real DOM groups; a step must make the group narrower
  readonly offsetWidth?: number
}

interface FitRibbon extends FitClassList {
  /// the tab the band shows (`data-ribbon-body`), which picks the scaling order
  getAttribute?(name: string): string | null
  readonly scrollWidth: number
  readonly clientWidth: number
  querySelectorAll(selector: string): ArrayLike<FitGroup>
}

export interface FitResult {
  /// the tight metrics are on
  readonly tight: boolean
  /// groups showing their tall buttons as small rows
  readonly medium: number
  /// groups showing icons only
  readonly iconsOnly: number
  /// groups folded into one button
  readonly collapsed: number
}

/// dropdowns a ribbon control renders inside its group while open
const OPEN_MENUS = '.menu-select-drop, .sheets-color-pop'

function overflows(ribbon: FitRibbon): boolean {
  // 1px slack: a fractional --ui-scale zoom rounds scrollWidth up
  return ribbon.scrollWidth > ribbon.clientWidth + 1
}

/// A group can go medium when it holds two or more tall buttons (one tall
/// button, like Paste or the Genspark entry, stays tall until it folds).
function canGoMedium(group: FitGroup): boolean {
  return (group.querySelectorAll?.(TALL_BUTTONS).length ?? 0) >= 2
}

/// The ⌄ and the caption of a large split button (LargeSplit): parts of one control.
const SPLIT_PARTS = '.split-large-caret, .split-large-label'

/// A group holding a single control (New Comment, Link) keeps it: folding it
/// would swap a one-click button for a dropdown of that same button.
/// The entries of a menu the control has open are not controls of the group:
/// counting them would fold the group, and hide the menu, as soon as it opens.
function canFold(group: FitGroup): boolean {
  const buttons = group.querySelectorAll?.(':scope > .ribbon-group-content button')
  if (!buttons) return true
  // a split button is one control drawn as three buttons (glyph, ⌄, caption):
  // only its glyph counts
  const own = Array.from(buttons as ArrayLike<Partial<Element> | undefined>).filter(
    (button) => !button?.closest?.(OPEN_MENUS) && !button?.matches?.(SPLIT_PARTS),
  )
  return own.length > 1
}

const STEP_CLASS: Record<ScalingStep, Step> = {
  rows: MEDIUM_CLASS,
  icons: ICONS_ONLY_CLASS,
  fold: COLLAPSED_CLASS,
}

/// Fit one band. Starts from the untouched band, so a wider window gets its
/// metrics and labels back. Steps run in the tab's Excel order, then the
/// generic fallback; a step that would not make its group narrower (a chart
/// group laid out as rows can come out wider) is skipped. Last, the tight
/// metrics go again if the band fits without them. The class changes and the
/// width reads all happen before the next paint, so nothing flickers.
export function fitRibbon(
  ribbon: FitRibbon,
  options: {
    compact?: boolean
    /// overrides the order looked up from the band's tab
    order?: readonly (readonly [string, ScalingStep])[]
  } = {},
): FitResult {
  const groups = Array.from(ribbon.querySelectorAll(':scope > .ribbon-group'))
  ribbon.classList.remove(TIGHT_CLASS)
  for (const group of groups) for (const step of STEPS) group.classList.remove(step)
  const none = { medium: 0, iconsOnly: 0, collapsed: 0 }
  if (!overflows(ribbon)) return { tight: false, ...none }
  ribbon.classList.add(TIGHT_CLASS)

  const flags = groups.map(() => new Set<Step>())
  // a folded group drops down at full size, so it shows none of the earlier steps
  const paint = (i: number): void => {
    const group = groups[i]!
    const set = flags[i]!
    for (const step of STEPS) {
      const on = step === COLLAPSED_CLASS || !set.has(COLLAPSED_CLASS) ? set.has(step) : false
      if (on) group.classList.add(step)
      else group.classList.remove(step)
    }
  }
  const tryStep = (i: number, step: Step): void => {
    const group = groups[i]!
    const set = flags[i]!
    if (set.has(step) || set.has(COLLAPSED_CLASS)) return
    if (step === MEDIUM_CLASS && (options.compact || !canGoMedium(group))) return
    if (step === COLLAPSED_CLASS && !canFold(group)) return
    const before = group.offsetWidth
    set.add(step)
    paint(i)
    const after = group.offsetWidth
    if (before !== undefined && after !== undefined && after >= before) {
      set.delete(step)
      paint(i)
    }
  }

  const tab = ribbon.getAttribute?.('data-ribbon-body') ?? ''
  const order = options.order ?? RIBBON_SCALING[tab] ?? []
  const indexOf = new Map(groups.map((group, i) => [group.getAttribute?.('data-group') ?? '', i]))
  fitted: {
    for (const [key, step] of order) {
      if (!overflows(ribbon)) break fitted
      const i = indexOf.get(key)
      if (i !== undefined) tryStep(i, STEP_CLASS[step])
    }
    for (const step of STEPS) {
      for (let i = groups.length - 1; i >= 0; i--) {
        if (!overflows(ribbon)) break fitted
        tryStep(i, step)
      }
    }
  }
  ribbon.classList.remove(TIGHT_CLASS)
  const tight = overflows(ribbon)
  if (tight) ribbon.classList.add(TIGHT_CLASS)

  const shown = (step: Step) =>
    flags.filter((set) => set.has(step) && (step === COLLAPSED_CLASS || !set.has(COLLAPSED_CLASS)))
      .length
  return {
    tight,
    medium: shown(MEDIUM_CLASS),
    iconsOnly: shown(ICONS_ONLY_CLASS),
    collapsed: shown(COLLAPSED_CLASS),
  }
}

const MOTION: RibbonMotionSpec = {
  parts:
    '.ribbon-tool, .inline-tools > *, .tool-stack > *, .row-stack > *, .styles-stack > *, .check-column > *, .chart-grid > *',
  steps: `.${MEDIUM_CLASS}, .${ICONS_ONLY_CLASS}, .${COLLAPSED_CLASS}`,
  captions: '.ribbon-tool.large > span:not(.tool-icon-row)',
  skip: '.menu-select-drop, .sheets-color-pop',
}

/// Keep every band under `header` fitted: on resize (window, interface scale),
/// on tab switches and contextual tabs (subtree changes), on value text that
/// changes a trigger width (number format), on density changes (the header's
/// own class), and once the web fonts have loaded. Two observers, not one:
/// watching class changes across the subtree would catch fitRibbon's own
/// toggles and loop.
export function installRibbonFit(header: HTMLElement): () => void {
  let frame = 0
  const run = (): void => {
    frame = 0
    const compact = header.classList.contains('ribbon-compact')
    for (const ribbon of header.querySelectorAll<HTMLElement>('[data-ribbon-body]')) {
      // a step slides the controls to their new places instead of jumping them there
      withRibbonMotion(ribbon, MOTION, () => fitRibbon(ribbon, { compact }))
    }
  }
  const schedule = (): void => {
    if (!frame) frame = requestAnimationFrame(run)
  }
  const resize = new ResizeObserver(schedule)
  resize.observe(header)
  const content = new MutationObserver(schedule)
  content.observe(header, { childList: true, subtree: true, characterData: true })
  const density = new MutationObserver(schedule)
  density.observe(header, { attributes: true, attributeFilter: ['class'] })
  void document.fonts?.ready.then(schedule)
  schedule()
  return () => {
    resize.disconnect()
    content.disconnect()
    density.disconnect()
    if (frame) cancelAnimationFrame(frame)
  }
}
