/**
 * Dialogs move by their title area, as Office's desktop dialogs do. One delegated
 * listener serves every dialog of an app: a dialog is the card inside one of the
 * backdrops below, so it needs no code of its own.
 *
 *  - the handle is the strip from the card's top edge to the bottom of its title,
 *    minus any control in it
 *  - the title strip stays reachable: never above the backdrop, never fully off a side
 *  - a dialog opens centered every time; the offset lives on the card's element
 *  - letting go over the backdrop is not a click on it, so it does not close the dialog
 */
const BACKDROPS = [
  '.modal-backdrop',
  '.dialog-backdrop',
  '.modal-overlay',
  '.pdf-modal-mask',
  '.gs-imgdlg-mask',
  '.image-host-backdrop',
  '.redact-dialog-mask',
  // Markdown names its backdrop what HTML names its card
  '.redact-dialog:has(> .redact-dialog-card)',
  '.set-overlay',
].join(',')

/** dialogs that float without a backdrop */
const FLOATING = '.dialog-floating'

const TITLES = [
  '.pdf-modal-title',
  '.gs-imgdlg-title',
  '.image-host-title',
  '.redact-dialog-title',
  '.table-properties-header',
  '.set-header',
  'header',
  'h2',
  'h3',
].join(',')

const CONTROLS =
  'button, input, select, textarea, a, label, canvas, img, iframe, [contenteditable], [tabindex]:not([tabindex="-1"]), [role="tab"], [role="button"], [role="slider"]'

/** a press that travels less than this is a click */
const THRESHOLD = 3
/** handle height for a card without a title at its top */
const BARE_STRIP = 32
/** a heading further down than this is a section's, not the dialog's */
const TITLE_REACH = 80
/** how much of the title strip stays inside at the left and right */
const KEEP_X = 120

interface Drag {
  card: HTMLElement
  pointerId: number
  startX: number
  startY: number
  left: number
  top: number
  moved: boolean
}

function cardAt(target: Element): HTMLElement | null {
  const root = target.closest<HTMLElement>(`${BACKDROPS},${FLOATING}`)
  if (!root) return null
  if (root.matches(FLOATING)) return root
  for (const child of root.children) {
    if (child !== target && !child.contains(target)) continue
    return child instanceof HTMLElement ? child : null
  }
  return null
}

function stripHeight(card: HTMLElement): number {
  const top = card.getBoundingClientRect().top
  const title = card.querySelector(TITLES)?.getBoundingClientRect()
  if (!title || title.top - top > TITLE_REACH) return BARE_STRIP
  return Math.max(BARE_STRIP, title.bottom - top)
}

function onControl(target: Element, card: HTMLElement): boolean {
  const control = target.closest(CONTROLS)
  return control !== null && control !== card && card.contains(control)
}

/** Put the card's corner at a viewport point, held to where its title stays reachable. */
function place(card: HTMLElement, left: number, top: number): void {
  const view = card.ownerDocument.defaultView!
  const floating = card.matches(FLOATING)
  const box =
    (floating ? null : card.parentElement?.getBoundingClientRect()) ??
    new view.DOMRect(0, 0, view.innerWidth, view.innerHeight)
  const rect = card.getBoundingClientRect()
  const keep = Math.min(KEEP_X, rect.width)
  const x = Math.min(box.right - keep, Math.max(box.left + keep - rect.width, left))
  const y = Math.max(box.top, Math.min(box.bottom - stripHeight(card), top))
  if (floating) {
    card.style.right = 'auto'
    card.style.bottom = 'auto'
    card.style.left = `${x}px`
    card.style.top = `${y}px`
    return
  }
  // An offset rather than a transform: a transformed card would become the containing
  // block of the fixed menus and nested dialogs inside it.
  if (view.getComputedStyle(card).position === 'static') card.style.position = 'relative'
  card.style.left = `${(parseFloat(card.style.left) || 0) + x - rect.left}px`
  card.style.top = `${(parseFloat(card.style.top) || 0) + y - rect.top}px`
}

export function installDialogDrag(doc: Document = document): () => void {
  const view = doc.defaultView!
  const placed = new Set<HTMLElement>()
  let drag: Drag | null = null
  let swallowClick = false

  const onDown = (e: PointerEvent) => {
    swallowClick = false
    if (e.button !== 0 || !e.isPrimary || !(e.target instanceof view.Element)) return
    const card = cardAt(e.target)
    if (!card || onControl(e.target, card)) return
    const rect = card.getBoundingClientRect()
    if (e.clientY > rect.top + stripHeight(card)) return
    drag = {
      card,
      pointerId: e.pointerId,
      startX: e.clientX,
      startY: e.clientY,
      left: rect.left,
      top: rect.top,
      moved: false,
    }
  }

  // keeps the focus in the dialog's field and the title's text unselected
  const onMouseDown = (e: MouseEvent) => {
    if (drag) e.preventDefault()
  }

  const onMove = (e: PointerEvent) => {
    if (!drag || e.pointerId !== drag.pointerId) return
    const dx = e.clientX - drag.startX
    const dy = e.clientY - drag.startY
    if (!drag.moved) {
      if (Math.hypot(dx, dy) < THRESHOLD) return
      drag.moved = true
      placed.add(drag.card)
      // moves keep coming over a preview iframe and outside the window
      drag.card.setPointerCapture?.(e.pointerId)
      // the tab row is a window-drag region: a dialog lying over it keeps its own presses
      drag.card.style.setProperty('-webkit-app-region', 'no-drag')
    }
    place(drag.card, drag.left + dx, drag.top + dy)
  }

  const onEnd = (e: PointerEvent) => {
    if (!drag || e.pointerId !== drag.pointerId) return
    if (drag.moved) {
      swallowClick = true
      view.setTimeout(() => {
        swallowClick = false
      }, 0)
    }
    drag = null
  }

  const onClick = (e: MouseEvent) => {
    if (!swallowClick) return
    swallowClick = false
    e.stopPropagation()
    e.preventDefault()
  }

  const onResize = () => {
    for (const card of placed) {
      if (!card.isConnected) {
        placed.delete(card)
        continue
      }
      const rect = card.getBoundingClientRect()
      if (rect.width > 0) place(card, rect.left, rect.top)
    }
  }

  view.addEventListener('pointerdown', onDown, true)
  view.addEventListener('mousedown', onMouseDown, true)
  view.addEventListener('pointermove', onMove, true)
  view.addEventListener('pointerup', onEnd, true)
  view.addEventListener('pointercancel', onEnd, true)
  view.addEventListener('click', onClick, true)
  view.addEventListener('resize', onResize)
  return () => {
    view.removeEventListener('pointerdown', onDown, true)
    view.removeEventListener('mousedown', onMouseDown, true)
    view.removeEventListener('pointermove', onMove, true)
    view.removeEventListener('pointerup', onEnd, true)
    view.removeEventListener('pointercancel', onEnd, true)
    view.removeEventListener('click', onClick, true)
    view.removeEventListener('resize', onResize)
  }
}
