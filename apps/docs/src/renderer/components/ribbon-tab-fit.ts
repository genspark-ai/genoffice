/**
 * The ribbon's tab row never wraps a label: a narrow window used to squeeze
 * each tab until its words stood one glyph per line. Instead the row gives way
 * in steps, the way Office and Pages keep a tab strip on one line: first the
 * tabs' padding tightens, then the AutoSave caption leaves (the switch stays),
 * and then whole tabs move into a "more" menu at the row's end, least used
 * first. Home and the tab showing always stay on the row.
 *
 * Like ribbon-fit, each pass starts from a clean slate and stops at the first
 * step that fits, so the outcome is a pure function of the row's width.
 */

/** row attribute: 1 = tighter tab padding, 2 = also no AutoSave caption */
export const SQUEEZE = 'data-squeeze'
/** row attribute present while at least one tab is in the more menu */
export const OVERFLOW = 'data-tab-overflow'
/** tab attribute: this tab is in the more menu */
export const TAB_OUT = 'data-tab-out'

/** Word's least used tabs leave first; contextual tabs only after all of these */
const LEAVE_ORDER = [
  'zotero',
  'mailings',
  'references',
  'draw',
  'design',
  'layout',
  'review',
  'view',
  'insert',
]

/**
 * The tabs that may move into the more menu, in the order they go: the regular
 * tabs by LEAVE_ORDER, then contextual ones from the right. Home and the active
 * tab never leave.
 */
export function tabLeaveOrder(tabs: string[], active: string): string[] {
  const movable = tabs.filter((name) => name !== 'home' && name !== active)
  const ranked = LEAVE_ORDER.filter((name) => movable.includes(name))
  const rest = movable.filter((name) => !LEAVE_ORDER.includes(name)).reverse()
  return [...ranked, ...rest]
}

/** the room the row's in-flow items take, margins and gaps included */
function rowNeed(row: HTMLElement): number {
  const style = getComputedStyle(row)
  const gap = parseFloat(style.columnGap) || 0
  let need = (parseFloat(style.paddingLeft) || 0) + (parseFloat(style.paddingRight) || 0)
  let items = 0
  for (const child of row.children) {
    if (!(child instanceof HTMLElement) || child.classList.contains('ribbon-tabs-spacer')) continue
    const cs = getComputedStyle(child)
    if (cs.display === 'none' || cs.position === 'absolute' || cs.position === 'fixed') continue
    need +=
      child.getBoundingClientRect().width +
      (parseFloat(cs.marginLeft) || 0) +
      (parseFloat(cs.marginRight) || 0)
    items++
  }
  return need + gap * Math.max(0, items - 1)
}

/**
 * Fit the row and return the tabs now in the more menu (row order). `tabs` is
 * the row's tab names in order; each tab button carries `data-tab="<name>"`.
 */
export function fitTabRow(row: HTMLElement, tabs: string[], active: string): string[] {
  const tabEl = (name: string) => row.querySelector<HTMLElement>(`[data-tab="${name}"]`)
  row.removeAttribute(SQUEEZE)
  row.removeAttribute(OVERFLOW)
  for (const name of tabs) tabEl(name)?.removeAttribute(TAB_OUT)
  // rounding slack: a 0.5px overshoot is not worth a step
  const fits = () => rowNeed(row) <= row.clientWidth + 0.5
  if (fits()) return []
  row.setAttribute(SQUEEZE, '1')
  if (fits()) return []
  row.setAttribute(SQUEEZE, '2')
  if (fits()) return []
  const out = new Set<string>()
  for (const name of tabLeaveOrder(tabs, active)) {
    const el = tabEl(name)
    if (!el) continue
    el.setAttribute(TAB_OUT, '')
    row.setAttribute(OVERFLOW, '')
    out.add(name)
    if (fits()) break
  }
  return tabs.filter((name) => out.has(name))
}
