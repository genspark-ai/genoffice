/* Office-style ScreenTips for ribbon/toolbar buttons: one delegated listener
 * drives a single fixed-position tip element, replacing the native `title`
 * attribute (whose ~1s delay is not adjustable and whose styling cannot show
 * shortcuts or descriptions).
 *
 * Markup contract, on any element:
 *   data-tip        — command name (required; the tip line)
 *   data-tip-kbd    — optional shortcut, rendered dimmed after the name
 *   data-tip-detail — optional one-line description under the name
 *   data-tip-anchor — optional descendant selector; the tip is positioned
 *                     relative to that element instead of the host (e.g. a
 *                     wide row anchoring its tip to a trailing icon)
 *   data-tip-place  — optional 'right' places the tip beside the anchor,
 *                     vertically centered (default: below, centered)
 *
 * Timing follows the Windows/Office ScreenTip standard: 500ms initial delay,
 * fast (100ms) reshow while "warm" — a tip was visible less than 500ms ago —
 * so sweeping the pointer along a toolbar walks the tip across the buttons,
 * and auto-hide after 5s of resting on the same control. Clicking hides the
 * tip and keeps it hidden until the pointer leaves that control. Keyboard
 * focus shows the tip too, Escape or blur hides it, and the visible tip is
 * linked to its anchor through aria-describedby. */

const INITIAL_DELAY_MS = 500
const RESHOW_DELAY_MS = 100
const WARM_WINDOW_MS = 500
const AUTO_HIDE_MS = 5000
const OFFSET_PX = 6
// gap between the lowest thing the control shows and a tip placed below it
const BELOW_GAP_PX = 10
// controls up to this tall are a single plate; a glyph sits about 4px inside it
const COMPACT_MAX_PX = 32
const COMPACT_INSET_PX = 4
const EDGE_PAD_PX = 4
// The cursor image hangs about 20px below its hotspot at the default pointer
// size: the tip starts just clear of it. 40px (room for a 2x pointer) left the
// tip so far under a small icon that it no longer read as belonging to it.
const CURSOR_CLEARANCE_PX = 24

interface TipState {
  el: HTMLDivElement
  name: HTMLSpanElement
  kbd: HTMLSpanElement
  detail: HTMLDivElement
}

let tip: TipState | null = null
let showTimer: number | null = null
let autoHideTimer: number | null = null
let anchor: Element | null = null
let described: Element | null = null
// clicked anchor: the tip stays hidden until the pointer leaves it (Office behavior)
let suppressed: Element | null = null
let warmUntil = 0
let pointer: { x: number; y: number } | null = null

function ensureTip(doc: Document): TipState {
  if (tip && tip.el.isConnected) return tip
  const el = doc.createElement('div')
  el.className = 'ui-screentip'
  el.id = 'ui-screentip'
  el.setAttribute('role', 'tooltip')
  const name = doc.createElement('span')
  name.className = 'ui-screentip-name'
  const kbd = doc.createElement('span')
  kbd.className = 'ui-screentip-kbd'
  const detail = doc.createElement('div')
  detail.className = 'ui-screentip-detail'
  el.append(name, kbd, detail)
  doc.body.appendChild(el)
  tip = { el, name, kbd, detail }
  return tip
}

/** Bottom of what the control actually shows (its glyph, its caption text),
 *  which can sit well above the bottom of its box: a tall ribbon button keeps
 *  room for a second caption line, so a tip hung off the box stood 20px under
 *  a one-line caption while it hugged an icon button. Invisible children (a
 *  cover dropdown, a visually hidden name, text collapsed to font-size 0) do
 *  not count. Falls back to the box where nothing can be measured. */
function visibleBottom(el: Element, box: DOMRect): number {
  const doc = el.ownerDocument
  const view = doc.defaultView
  if (!view) return box.bottom
  let bottom = -Infinity
  const consider = (r: DOMRect | undefined): void => {
    if (r && r.width > 1 && r.height > 1 && r.bottom > bottom) bottom = r.bottom
  }
  const shown = (node: Element): boolean => {
    const cs = view.getComputedStyle(node)
    return cs.visibility !== 'hidden' && cs.display !== 'none' && cs.opacity !== '0'
  }
  const walker = doc.createTreeWalker(el, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT)
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node.nodeType === Node.TEXT_NODE) {
      const parent = node.parentElement
      if (!node.textContent?.trim() || !parent || !shown(parent)) continue
      if (parseFloat(view.getComputedStyle(parent).fontSize) === 0) continue
      const range = doc.createRange()
      range.selectNodeContents(node)
      if (typeof range.getBoundingClientRect === 'function') consider(range.getBoundingClientRect())
    } else if (node instanceof Element && /^(svg|img|canvas|input)$/i.test(node.tagName)) {
      if (shown(node)) consider(node.getBoundingClientRect())
    }
  }
  if (bottom === -Infinity) return box.bottom
  // a compact control's box is its hover plate: the tip clears the plate by
  // the same margin whether the glyph inside is an 18px icon or an 8px chevron
  if (box.height <= COMPACT_MAX_PX) bottom = Math.max(bottom, box.bottom - COMPACT_INSET_PX)
  return Math.min(box.bottom, Math.max(bottom, box.top + Math.min(8, box.height)))
}

function cancelShow(): void {
  if (showTimer !== null) {
    window.clearTimeout(showTimer)
    showTimer = null
  }
}

/** The box a tip hangs from. A control laid out as `display: contents` (the
 *  glyph half of a split button, whose glyph and caption are placed by the
 *  pill around it) has no box of its own and measures 0 x 0 at the origin, so
 *  its tip landed in the window's corner: take the box its children make. */
function anchorBox(el: Element): DOMRect {
  const own = el.getBoundingClientRect()
  if (own.width > 0 || own.height > 0) return own
  let left = Infinity
  let top = Infinity
  let right = -Infinity
  let bottom = -Infinity
  for (const child of Array.from(el.children)) {
    const r = child.getBoundingClientRect()
    if (r.width === 0 && r.height === 0) continue
    left = Math.min(left, r.left)
    top = Math.min(top, r.top)
    right = Math.max(right, r.right)
    bottom = Math.max(bottom, r.bottom)
  }
  if (!Number.isFinite(left)) return own
  const box = {
    left,
    top,
    right,
    bottom,
    x: left,
    y: top,
    width: right - left,
    height: bottom - top,
  }
  return { ...box, toJSON: () => box }
}

function hide(): void {
  cancelShow()
  if (autoHideTimer !== null) {
    window.clearTimeout(autoHideTimer)
    autoHideTimer = null
  }
  if (tip && tip.el.style.visibility === 'visible') {
    tip.el.style.visibility = 'hidden'
    warmUntil = Date.now() + WARM_WINDOW_MS
  }
  described?.removeAttribute('aria-describedby')
  described = null
  anchor = null
}

function show(el: Element, doc: Document): void {
  const text = el.getAttribute('data-tip')
  if (!text) return
  const t = ensureTip(doc)
  t.name.textContent = text
  const kbd = el.getAttribute('data-tip-kbd')
  t.kbd.textContent = kbd ?? ''
  t.kbd.style.display = kbd ? '' : 'none'
  const detail = el.getAttribute('data-tip-detail')
  t.detail.textContent = detail ?? ''
  t.detail.style.display = detail ? '' : 'none'

  // measure hidden, then place below what the control shows (above when it would clip);
  // data-tip-anchor re-anchors to a descendant, data-tip-place='right' puts
  // the tip beside the anchor instead of under it
  t.el.style.visibility = 'hidden'
  t.el.style.left = '0px'
  t.el.style.top = '0px'
  const anchorSel = el.getAttribute('data-tip-anchor')
  const anchorEl = (anchorSel && el.querySelector(anchorSel)) || el
  const rect = anchorBox(anchorEl)
  const tipRect = t.el.getBoundingClientRect()
  const maxLeft = window.innerWidth - tipRect.width - EDGE_PAD_PX
  let left: number
  let top: number
  if (el.getAttribute('data-tip-place') === 'right') {
    left = rect.right + OFFSET_PX
    if (left > maxLeft) left = Math.max(EDGE_PAD_PX, rect.left - tipRect.width - OFFSET_PX)
    top = Math.max(
      EDGE_PAD_PX,
      Math.min(
        rect.top + rect.height / 2 - tipRect.height / 2,
        window.innerHeight - tipRect.height - EDGE_PAD_PX,
      ),
    )
  } else {
    left = Math.max(EDGE_PAD_PX, Math.min(rect.left + rect.width / 2 - tipRect.width / 2, maxLeft))
    top = visibleBottom(anchorEl, rect) + BELOW_GAP_PX
    if (
      pointer &&
      pointer.x >= rect.left &&
      pointer.x <= rect.right &&
      pointer.y >= rect.top &&
      pointer.y <= rect.bottom
    )
      top = Math.max(top, pointer.y + CURSOR_CLEARANCE_PX)
    if (top + tipRect.height > window.innerHeight - EDGE_PAD_PX)
      top = rect.top - tipRect.height - OFFSET_PX
  }
  t.el.style.left = `${Math.round(left)}px`
  t.el.style.top = `${Math.round(top)}px`
  t.el.style.visibility = 'visible'
  el.setAttribute('aria-describedby', t.el.id)
  described = el

  if (autoHideTimer !== null) window.clearTimeout(autoHideTimer)
  autoHideTimer = window.setTimeout(hide, AUTO_HIDE_MS)
}

/** Install the global ScreenTip listeners. Call once from the app entry; returns an uninstaller. */
export function installScreenTips(doc: Document = document): () => void {
  const arm = (target: EventTarget | null): void => {
    const el = (target instanceof Element ? target : null)?.closest('[data-tip]') ?? null
    if (el === anchor) return
    if (suppressed && suppressed !== el) suppressed = null
    hide()
    if (!el || el === suppressed) return
    anchor = el
    const delay = Date.now() < warmUntil ? RESHOW_DELAY_MS : INITIAL_DELAY_MS
    showTimer = window.setTimeout(() => {
      showTimer = null
      // the anchor may have been re-rendered or removed while the timer ran
      if (anchor === el && el.isConnected) show(el, doc)
    }, delay)
  }
  const onPointerOver = (e: PointerEvent): void => {
    pointer = { x: e.clientX, y: e.clientY }
    arm(e.target)
  }
  const onPointerMove = (e: PointerEvent): void => {
    pointer = { x: e.clientX, y: e.clientY }
  }
  const onFocusIn = (e: FocusEvent): void => arm(e.target)
  const onFocusOut = (e: FocusEvent): void => {
    if (anchor && e.target instanceof Node && anchor.contains(e.target)) hide()
  }
  const onKeyDown = (e: KeyboardEvent): void => {
    if (e.key === 'Escape') hide()
  }
  // pointer left the window entirely (no pointerover follows)
  const onPointerOut = (e: PointerEvent): void => {
    if (!e.relatedTarget) {
      suppressed = null
      pointer = null
      hide()
    }
  }
  const onPointerDown = (): void => {
    suppressed = anchor
    hide()
    warmUntil = 0
  }
  const onHide = (): void => hide()

  doc.addEventListener('pointerover', onPointerOver, true)
  doc.addEventListener('pointermove', onPointerMove, { capture: true, passive: true })
  doc.addEventListener('pointerout', onPointerOut, true)
  doc.addEventListener('pointerdown', onPointerDown, true)
  doc.addEventListener('focusin', onFocusIn, true)
  doc.addEventListener('focusout', onFocusOut, true)
  doc.addEventListener('keydown', onKeyDown, true)
  doc.addEventListener('scroll', onHide, true)
  window.addEventListener('blur', onHide)
  window.addEventListener('resize', onHide)
  return () => {
    doc.removeEventListener('pointerover', onPointerOver, true)
    doc.removeEventListener('pointermove', onPointerMove, true)
    doc.removeEventListener('pointerout', onPointerOut, true)
    doc.removeEventListener('pointerdown', onPointerDown, true)
    doc.removeEventListener('focusin', onFocusIn, true)
    doc.removeEventListener('focusout', onFocusOut, true)
    doc.removeEventListener('keydown', onKeyDown, true)
    doc.removeEventListener('scroll', onHide, true)
    window.removeEventListener('blur', onHide)
    window.removeEventListener('resize', onHide)
    hide()
    tip?.el.remove()
    tip = null
    pointer = null
  }
}
