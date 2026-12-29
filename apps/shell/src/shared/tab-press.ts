/**
 * Whose a press on the tab bar is.
 *
 * Pressing a background tab makes it the current one, and the current tab is
 * wider — so between the two presses of a double-click the strip re-arranges
 * under the pointer. The second press can then fall on that tab's own close
 * button, on a neighbour, or on "+": a double-click meant to rename a tab
 * closed it, or switched to another one.
 *
 * The rule here: the later presses of a multi-click belong to the tab its
 * first press landed on, wherever the strip has put things since. They are
 * never taken for what happens to be under the pointer by then. A multi-click
 * that began on a close button is a run of closes and is left alone, as is one
 * that began off the tabs.
 *
 * Free of the DOM so it can be unit-tested; TabBar feeds it every left press.
 */

export interface TabPress {
  /** the press's click count: 1 for a first press, 2 for the second of a double-click, … */
  count: number
  /** the tab under the pointer, if any */
  tabId: string | null
  /** on a tab's close button */
  onClose: boolean
  /** inside the rename box */
  inRename: boolean
}

export type PressVerdict =
  /** an ordinary press: it is for what is under the pointer */
  | { kind: 'pass' }
  /** it belongs to `tabId`, not to what is under the pointer; `rename` on the second press of a double-click */
  | { kind: 'redirect'; tabId: string; rename: boolean }

export interface PressJudgement {
  /** the tab on whose body the multi-click now in progress began; null when it began elsewhere */
  began: string | null
  verdict: PressVerdict
}

/**
 * @param began where the multi-click in progress began, as the last call answered (null at first)
 */
export function judgePress(began: string | null, press: TabPress): PressJudgement {
  // a first press starts over: on a tab's body it chooses that tab
  if (press.count <= 1)
    return { began: press.onClose ? null : press.tabId, verdict: { kind: 'pass' } }
  if (began === null || press.inRename) return { began, verdict: { kind: 'pass' } }
  // still on the body of the tab the first press chose: nothing moved it away
  if (press.tabId === began && !press.onClose) return { began, verdict: { kind: 'pass' } }
  return { began, verdict: { kind: 'redirect', tabId: began, rename: press.count === 2 } }
}
