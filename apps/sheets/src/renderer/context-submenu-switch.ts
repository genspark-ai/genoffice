/**
 * Context-menu submenus that change over the way a macOS menu's do.
 *
 * Univer keeps one submenu per item and closes it 500 ms after the pointer
 * leaves that item. Moving from Insert to Delete therefore opens Delete's
 * submenu while Insert's still stands for half a second, the two stacked.
 * In a macOS menu (and Excel's), the old submenu goes the moment another
 * item of the same menu is entered, unless the pointer is heading for it:
 * a diagonal move from Insert toward its submenu crosses Delete, and there
 * the open submenu stays and Delete's waits.
 *
 * Univer's timer cannot be shortened from outside, so a submenu due to close
 * is hidden instead (STALE_ATTR, styles.css) until Univer unmounts it, or
 * shown again if the pointer comes back to its item first.
 */

const SUBMENU_SELECTOR = '[data-u-context-menu-submenu]'
/// the menu a pointer is in: the cell menu's panel, or a submenu
const PANEL_SELECTOR = `.univer-popup > section > div, ${SUBMENU_SELECTOR}`
/// a menu row: Univer wraps each item's button in one of these
const ITEM_SELECTOR = '.univer-relative'
export const STALE_ATTR = 'data-submenu-stale'

/// how long a move toward a submenu counts as heading there once the pointer stops
export const AIM_GRACE_MS = 150
/// the apex of the aim triangle: where the pointer was this long ago
const APEX_AGE_MS = 40
/// slack around the submenu's near edge, so a move at its corner still counts
const EDGE_SLACK = 6

export interface Point {
  readonly x: number
  readonly y: number
}

export interface Box {
  readonly left: number
  readonly right: number
  readonly top: number
  readonly bottom: number
}

function sign(p: Point, a: Point, b: Point): number {
  return (p.x - b.x) * (a.y - b.y) - (a.x - b.x) * (p.y - b.y)
}

function inTriangle(p: Point, a: Point, b: Point, c: Point): boolean {
  const d1 = sign(p, a, b)
  const d2 = sign(p, b, c)
  const d3 = sign(p, c, a)
  const negative = d1 < 0 || d2 < 0 || d3 < 0
  const positive = d1 > 0 || d2 > 0 || d3 > 0
  return !(negative && positive)
}

/// Whether the pointer, now at `to` and earlier at `from`, is heading for the
/// submenu `menu`: `to` lies in the triangle from `from` to the near edge of
/// the submenu (the edge facing the pointer).
export function headsFor(from: Point, to: Point, menu: Box): boolean {
  if (from.x === to.x && from.y === to.y) return false
  const nearX = from.x <= menu.left ? menu.left : from.x >= menu.right ? menu.right : null
  if (nearX === null) return false
  const top = { x: nearX, y: menu.top - EDGE_SLACK }
  const bottom = { x: nearX, y: menu.bottom + EDGE_SLACK }
  return inTriangle(to, from, top, bottom)
}

function box(el: Element): Box {
  const r = el.getBoundingClientRect()
  return { left: r.left, right: r.right, top: r.top, bottom: r.bottom }
}

export function installContextSubmenuSwitch(root: Document = document): { dispose(): void } {
  /// which item opened each submenu
  const owners = new WeakMap<Element, Element>()
  /// the submenu item the pointer last entered, owner of the next submenu to mount
  let hoveredOwner: Element | null = null
  const trail: { x: number; y: number; t: number }[] = []
  let graceTimer = 0
  let last: { x: number; y: number; target: Element } | null = null

  const setStale = (submenu: Element, stale: boolean) => {
    if (stale) submenu.setAttribute(STALE_ATTR, '')
    else submenu.removeAttribute(STALE_ATTR)
  }

  const evaluate = (point: Point, target: Element, aimAllowed: boolean) => {
    const panel = target.closest(PANEL_SELECTOR)
    if (!panel) return
    const item = target.closest(ITEM_SELECTOR)
    const here = item && panel.contains(item) ? item : null
    // the pointer inside a submenu keeps that submenu and its ancestors
    const inside = target.closest(SUBMENU_SELECTOR)
    const apex = trail[0]
    const submenus = Array.from(root.querySelectorAll(SUBMENU_SELECTOR))
    // a submenu whose item is elsewhere in this panel and the pointer is heading for
    const aimed = submenus.find((s) => {
      const owner = owners.get(s)
      return (
        aimAllowed &&
        apex &&
        owner &&
        owner !== here &&
        !s.hasAttribute(STALE_ATTR) &&
        owner.closest(PANEL_SELECTOR) === panel &&
        headsFor(apex, point, box(s))
      )
    })
    for (const submenu of submenus) {
      if (submenu === inside) continue
      const owner = owners.get(submenu)
      if (!owner || owner.closest(PANEL_SELECTOR) !== panel) continue
      if (aimed) setStale(submenu, submenu !== aimed)
      else setStale(submenu, owner !== here)
    }
    window.clearTimeout(graceTimer)
    graceTimer = aimed
      ? window.setTimeout(() => last && evaluate(last, last.target, false), AIM_GRACE_MS)
      : 0
  }

  const onMove = (event: PointerEvent) => {
    const target = event.target
    if (!(target instanceof Element)) return
    const now = performance.now()
    trail.push({ x: event.clientX, y: event.clientY, t: now })
    // keep the newest sample at least APEX_AGE_MS old as the apex
    while (trail.length > 2 && now - trail[1]!.t >= APEX_AGE_MS) trail.shift()
    last = { x: event.clientX, y: event.clientY, target }
    const item = target.closest(ITEM_SELECTOR)
    if (item && target.closest(PANEL_SELECTOR)) hoveredOwner = item
    evaluate(last, target, true)
  }

  const onMount = (records: MutationRecord[]) => {
    for (const record of records) {
      for (const node of record.addedNodes) {
        if (!(node instanceof Element)) continue
        const submenu = node.matches(SUBMENU_SELECTOR) ? node : node.querySelector(SUBMENU_SELECTOR)
        if (!submenu || owners.has(submenu) || !hoveredOwner) continue
        owners.set(submenu, hoveredOwner)
        // a submenu mounted while the pointer heads for another waits its turn
        if (last) evaluate(last, last.target, true)
      }
    }
  }

  const observer = new MutationObserver(onMount)
  observer.observe(root.body, { childList: true, subtree: true })
  root.addEventListener('pointermove', onMove, true)
  return {
    dispose() {
      observer.disconnect()
      root.removeEventListener('pointermove', onMove, true)
      window.clearTimeout(graceTimer)
    },
  }
}
