/**
 * The pictures of a header or footer that are no part of its text, and how
 * they are selected. A floating one (the page-hf-float-img layer) is moved and
 * resized: in header or footer editing a press selects it (frame and handles)
 * and a drag moves it; a double-click on one from the body opens the editing
 * of its strip with it selected, and one in editing opens the Format Picture
 * pane. One on a line of its own (the strip's page-hf-images) is selected by
 * a press in editing and stays where it stands. What is selected is what
 * Insert Link links. The float layer stays pointer-events: none (body
 * paragraphs paint over it), so presses are hit-tested against the pictures'
 * boxes.
 */
import type { HfPictureEdit } from '@genoffice/docx-engine'
import type { HfView } from '../doc-state'
import { sizesAboutCentre } from './drawing-grid'
import { pointerDragRunning, trackPointerDrag } from './pointer-drag'

export interface HfFloatTarget {
  kind: 'header' | 'footer'
  section: number
  variant: HfView
  pageIdx: number
  /** ordinal of the picture's drawing in its part (HfImage.drawing, HfImage.hlinkDrawing) */
  drawing: number
  /** selected, not moved or resized: one on a line of its own, and a floating
   *  one of a footer (the lines of a footer flow around a picture placed from
   *  its paragraph only, which a move would take it off) */
  fixed?: true
}

/** the pictures a press can select: the floating ones, and those on a line of their own */
export const HF_PICTURE_SELECTOR = '.page-hf-float-img, .page-hf-images [data-hf-own-drawing]'

/** a picture's box in the strip: page-relative top-left plus size, CSS px */
type HfBox = Required<HfPictureEdit>

/** the selected picture and the box it shows at */
export interface HfFloatPick {
  target: HfFloatTarget
  box: HfBox
}

type Handle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w'
const HANDLES: readonly Handle[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']
const DRAG_THRESHOLD_PX = 3
const MIN_SIDE_PX = 12

/**
 * What a picture element carries for editing: a floating one its own tags
 * (tagHfFloatEl / makeHfFloatImgEl), one on a line of its own its ordinal,
 * with the strip it stands in telling the rest unless it tells that itself.
 */
export function hfPictureTargetOf(el: HTMLElement): HfFloatTarget | null {
  const own = el.dataset.hfOwnDrawing != null
  const drawing = own ? el.dataset.hfOwnDrawing : el.dataset.hfDrawing
  const strip = own && el.dataset.hfPageIdx == null ? el.closest<HTMLElement>('.page-hf') : el
  const { hfKind, hfSection, hfVariant, hfPageIdx } = strip?.dataset ?? {}
  if (drawing == null || hfSection == null || hfPageIdx == null) return null
  const kind = hfKind === 'footer' ? 'footer' : 'header'
  return {
    kind,
    section: Number(hfSection),
    variant: (hfVariant as HfView | undefined) ?? 'default',
    pageIdx: Number(hfPageIdx),
    drawing: Number(drawing),
    ...(own || kind === 'footer' ? { fixed: true as const } : {}),
  }
}
const targetOf = hfPictureTargetOf

// a drawing has one ordinal in its part, and a page shows one part of a kind
const sameTarget = (a: HfFloatTarget, b: HfFloatTarget): boolean =>
  a.kind === b.kind && a.pageIdx === b.pageIdx && a.drawing === b.drawing

/** a float layer element as the strip of `section` / `variant` on page `pageIdx` shows it */
export function tagHfFloatEl(
  el: HTMLElement,
  strip: { section: number; variant: HfView },
  pageIdx: number,
  kind: 'header' | 'footer' = 'header',
): HTMLElement {
  el.dataset.hfKind = kind
  el.dataset.hfSection = String(strip.section)
  el.dataset.hfVariant = strip.variant
  el.dataset.hfPageIdx = String(pageIdx)
  return el
}

/**
 * The picture of a header or footer under a point, of those a press can
 * select: floating ones in front of the text first, then those on a line of
 * their own, then (asked for) the ones behind the text; later ones first.
 */
export function hfPictureAt(
  root: ParentNode,
  x: number,
  y: number,
  // `fixed`: those on a line of their own count too
  opts: { behind: boolean; fixed: boolean },
): HTMLElement | null {
  let best: HTMLElement | null = null
  let bestRank = -1
  for (const el of Array.from(root.querySelectorAll<HTMLElement>(HF_PICTURE_SELECTOR))) {
    const target = targetOf(el)
    if (!target) continue
    const own = el.dataset.hfOwnDrawing != null
    if (own && !opts.fixed) continue
    const rank = own ? 1 : el.dataset.hfBehind == null ? 2 : 0
    if (rank === 0 && !opts.behind) continue
    const r = el.getBoundingClientRect()
    if (x < r.left || x > r.right || y < r.top || y > r.bottom) continue
    if (rank >= bestRank) {
      best = el
      bestRank = rank
    }
  }
  return best
}

/**
 * The picture of a header or footer whose link a modified click at a point
 * follows, by what lies over what there. The pictures take no pointer events,
 * so `target` is what of the text lies at the point, whether a picture covers
 * it or not.
 * - A picture in front of the text (or on a line of its own) covers the text:
 *   when it is linked its link is the one followed, whatever lies under it;
 *   when it is not, nothing of a strip is followed there.
 * - A picture behind the text is covered by the text: it is followed only
 *   while a header or footer is edited, where a press selects it, and only
 *   where the pointer is on no link, field, contents line or picture of the
 *   text.
 */
export function hfPictureFollowedAt(
  root: ParentNode,
  target: Element | null,
  x: number,
  y: number,
  opts: { editing: boolean; linked: (picture: HTMLElement) => boolean },
): HTMLElement | null {
  const front = hfPictureAt(root, x, y, { behind: false, fixed: true })
  if (front) return opts.linked(front) ? front : null
  if (!opts.editing) return null
  if (target?.closest('a[href], [data-instr-field], .doc-toc-line, img')) return null
  const behind = hfPictureAt(root, x, y, { behind: true, fixed: true })
  return behind && opts.linked(behind) ? behind : null
}

/** CSS zoom of the page canvas around el: client px divided by it are CSS px */
function zoomOf(el: Element): number {
  const zoomEl = el.closest('.doc-zoom') as HTMLElement | null
  return zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
}

/** the box the element is laid out at (makeHfFloatImgEl); one on a line of its own has a size only */
function boxOf(el: HTMLElement): HfBox | null {
  const fixed = el.dataset.hfOwnDrawing != null
  const x = fixed ? 0 : Number(el.dataset.pageX)
  const y = fixed ? 0 : Number(el.dataset.pageY)
  const w = Number(el.dataset.boxW) || el.offsetWidth
  const h = Number(el.dataset.boxH) || el.offsetHeight
  if (!Number.isFinite(x) || !Number.isFinite(y) || !(w > 0) || !(h > 0)) return null
  return { posXPx: x, posYPx: y, widthPx: w, heightPx: h }
}

const round1 = (v: number) => Math.round(v * 10) / 10

export function installHfFloatEdit(opts: {
  /** the scroller holding the pages */
  root: HTMLElement
  /** a header/footer strip editor is open */
  editing: () => boolean
  /** the document can be edited (not read-only / protected) */
  editable: () => boolean
  /** open the editing of the header or footer on page `pageIdx` */
  open: (kind: 'header' | 'footer', pageIdx: number) => void
  /** false when the edit could not be taken (the strip has no target) */
  commit: (target: HfFloatTarget, edit: HfPictureEdit) => boolean
  /** the picture selected from now on, told again when its box changes */
  onSelection: (pick: HfFloatPick | null) => void
  /** a double-click on a picture in header editing (Word opens Format Picture) */
  onDoubleClick: () => void
}): () => void {
  const { root } = opts
  let selected: HfFloatTarget | null = null
  /** a double-click from the body asked for header editing: the selection waits for it */
  let awaitingOpen = false
  let frame: HTMLDivElement | null = null
  let raf = 0
  let swallowDblClick = false
  /** a committed edit drawn on its element until pagination replaces the element */
  let shown: {
    el: HTMLElement
    target: HfFloatTarget
    box: HfBox
    restore: () => void
  } | null = null

  /** the picture under the point: in editing every one, from the body only a floating one in front of the text */
  const hitAt = (x: number, y: number, editing: boolean): HTMLElement | null =>
    hfPictureAt(root, x, y, { behind: editing, fixed: editing })
  const elOf = (t: HfFloatTarget): HTMLElement | null => {
    for (const el of Array.from(root.querySelectorAll<HTMLElement>(HF_PICTURE_SELECTOR))) {
      const target = targetOf(el)
      if (target && sameTarget(target, t)) return el
    }
    return null
  }

  // the frame follows its picture through scrolling, zoom, layout and the
  // pagination pass that rebuilds the layer, re-placed once per frame at most
  const schedule = () => {
    if (!raf) raf = requestAnimationFrame(place)
  }
  let mutations: MutationObserver | null = null
  let resizes: ResizeObserver | null = null
  const watch = () => {
    const want = selected != null || shown != null
    if (want === (mutations != null)) return
    if (want) {
      // class: header editing opening / closing; style: zoom, previews, re-placed layers
      mutations = new MutationObserver(schedule)
      mutations.observe(root, {
        subtree: true,
        childList: true,
        attributes: true,
        attributeFilter: ['class', 'style'],
      })
      resizes = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(schedule)
      resizes?.observe(root)
      root.addEventListener('scroll', schedule, true)
      window.addEventListener('resize', schedule)
    } else {
      mutations?.disconnect()
      resizes?.disconnect()
      mutations = resizes = null
      root.removeEventListener('scroll', schedule, true)
      window.removeEventListener('resize', schedule)
    }
  }

  const frameEl = (): HTMLDivElement => {
    if (frame) return frame
    frame = document.createElement('div')
    frame.className = 'doc-run-pic-frame hf-float-frame'
    for (const dir of HANDLES) {
      const h = document.createElement('span')
      h.className = `img-resize-handle img-resize-handle-${dir}`
      h.dataset.resizeHandle = dir
      h.setAttribute('aria-hidden', 'true')
      frame.append(h)
    }
    frame.addEventListener('mousedown', onHandleDown)
    document.body.append(frame)
    return frame
  }
  let told = ''
  const tell = (pick: HfFloatPick | null) => {
    const now = JSON.stringify(pick)
    if (now === told || (!pick && !told)) return
    told = pick ? now : ''
    opts.onSelection(pick)
  }
  const place = () => {
    raf = 0
    // pagination swapped in the re-placed element: the old one took the preview along
    if (shown && (!shown.el.isConnected || elOf(shown.target) !== shown.el)) {
      if (shown.el.isConnected) shown.restore()
      shown = null
    }
    if (selected) {
      if (opts.editing()) awaitingOpen = false
      else if (!awaitingOpen) selected = null
    }
    watch()
    const el = selected && !awaitingOpen ? elOf(selected) : null
    const rect = el?.getBoundingClientRect()
    // the pass that re-places the layer takes the element away for a moment: the selection stands
    if (!selected || awaitingOpen) tell(null)
    if (!el || !rect || !(rect.width > 0) || !(rect.height > 0)) {
      if (frame) frame.hidden = true
      return
    }
    const at = shown?.el === el ? shown.box : boxOf(el)
    if (selected && at) tell({ target: selected, box: at })
    const box = frameEl()
    box.hidden = false
    // one that is not moved or sized here: a frame without handles
    box.classList.toggle('hf-float-frame-fixed', !!selected?.fixed)
    box.style.left = `${rect.left}px`
    box.style.top = `${rect.top}px`
    box.style.width = `${rect.width}px`
    box.style.height = `${rect.height}px`
    // fixed over the window: handles scrolled under the ribbon / status bar stay hidden
    const port = root.getBoundingClientRect()
    for (const handle of Array.from(box.children) as HTMLElement[]) {
      const r = handle.getBoundingClientRect()
      const cx = r.left + r.width / 2
      const cy = r.top + r.height / 2
      const visible = cx >= port.left && cx <= port.right && cy >= port.top && cy <= port.bottom
      handle.style.visibility = visible ? '' : 'hidden'
    }
  }
  const select = (t: HfFloatTarget | null) => {
    selected = t
    if (!t) awaitingOpen = false
    watch()
    schedule()
  }
  /** selected and told at once: the menu a right press opens reads the selection */
  const selectNow = (t: HfFloatTarget) => {
    select(t)
    if (raf) cancelAnimationFrame(raf)
    place()
  }

  /** drag (move or resize) with a live preview on the element itself */
  const track = (
    e: MouseEvent,
    el: HTMLElement,
    target: HfFloatTarget,
    next: (start: HfBox, dx: number, dy: number, ev: MouseEvent) => HfBox,
    threshold: number,
  ) => {
    // where the element is laid out, and where the picture shows: an edit
    // committed a moment ago is still a preview until the pass re-places it
    const laid = boxOf(el)
    if (!laid) return
    const pending = shown?.el === el ? shown : null
    const start = pending?.box ?? laid
    const zoom = zoomOf(el)
    const x0 = e.clientX
    const y0 = e.clientY
    let active = threshold === 0
    const prior = { translate: el.style.translate, width: el.style.width, height: el.style.height }
    const restore =
      pending?.restore ??
      (() => {
        el.style.translate = prior.translate
        el.style.width = prior.width
        el.style.height = prior.height
      })
    if (pending) shown = null
    const draw = (box: HfBox) => {
      el.style.width = `${box.widthPx}px`
      el.style.height = `${box.heightPx}px`
      el.style.translate = `${box.posXPx - laid.posXPx}px ${box.posYPx - laid.posYPx}px`
    }
    const editAt = (ev: MouseEvent) =>
      next(start, (ev.clientX - x0) / zoom, (ev.clientY - y0) / zoom, ev)
    const onMove = (ev: MouseEvent) => {
      if (!active) {
        if (Math.hypot(ev.clientX - x0, ev.clientY - y0) < threshold) return
        active = true
      }
      document.body.classList.add('docs-run-pic-dragging')
      draw(editAt(ev))
    }
    /** the element as it showed before the press */
    const settleBack = () => {
      if (!pending) return restore()
      shown = pending
      draw(pending.box)
    }
    const onUp = (ev: MouseEvent) => {
      document.body.classList.remove('docs-run-pic-dragging')
      const box = active ? editAt(ev) : null
      const movedX = box != null && Math.abs(box.posXPx - start.posXPx) >= 0.5
      const movedY = box != null && Math.abs(box.posYPx - start.posYPx) >= 0.5
      const resized =
        box != null &&
        (Math.abs(box.widthPx - start.widthPx) >= 0.5 ||
          Math.abs(box.heightPx - start.heightPx) >= 0.5)
      if (!box || !(movedX || movedY || resized)) {
        settleBack()
        return
      }
      // only the axes the corner moved along: a resize from the far edge
      // leaves the picture's own position (base and offset) alone
      const edit: HfPictureEdit = {
        widthPx: Math.max(1, Math.round(box.widthPx)),
        heightPx: Math.max(1, Math.round(box.heightPx)),
      }
      if (movedX) edit.posXPx = round1(box.posXPx)
      if (movedY) edit.posYPx = round1(box.posYPx)
      if (!opts.commit(target, edit)) {
        restore()
        return
      }
      // the preview stays until pagination swaps in the re-placed element
      shown = { el, target, box, restore }
      watch()
    }
    trackPointerDrag(
      {
        move: onMove,
        drop: onUp,
        cancel: () => {
          document.body.classList.remove('docs-run-pic-dragging')
          settleBack()
          schedule()
        },
      },
      true,
    )
  }

  const startMove = (e: MouseEvent, el: HTMLElement, target: HfFloatTarget) =>
    track(
      e,
      el,
      target,
      (s, dx, dy) => ({ ...s, posXPx: s.posXPx + dx, posYPx: s.posYPx + dy }),
      DRAG_THRESHOLD_PX,
    )

  function onHandleDown(e: MouseEvent) {
    if (e.button !== 0 || !selected || selected.fixed) return
    const dir = (e.target as HTMLElement).closest<HTMLElement>('.img-resize-handle')?.dataset
      .resizeHandle as Handle | undefined
    const el = elOf(selected)
    if (!dir || !el) return
    // keeps the focus (and so header editing) in the strip editor
    e.preventDefault()
    e.stopPropagation()
    const west = dir.includes('w')
    const east = dir.includes('e')
    const north = dir.includes('n')
    const south = dir.includes('s')
    track(
      e,
      el,
      selected,
      (s, ddx, ddy, ev) => {
        // about the centre, the side across moves as far the other way
        const about = sizesAboutCentre(ev)
        const dx = about ? 2 * ddx : ddx
        const dy = about ? 2 * ddy : ddy
        let w = s.widthPx
        let h = s.heightPx
        if ((west || east) && (north || south)) {
          // corners keep the aspect ratio (Word)
          const delta =
            (dx * (west ? -1 : 1) * w + dy * (north ? -1 : 1) * h) / Math.max(1, w * w + h * h)
          const scale = Math.max(MIN_SIDE_PX / w, MIN_SIDE_PX / h, 1 + delta)
          w *= scale
          h *= scale
        } else if (west || east) w = Math.max(MIN_SIDE_PX, w + (west ? -dx : dx))
        else h = Math.max(MIN_SIDE_PX, h + (north ? -dy : dy))
        // the opposite edge stays put, or the centre
        const back = (side: boolean) => (about ? 0.5 : side ? 1 : 0)
        return {
          posXPx: s.posXPx + (s.widthPx - w) * back(west),
          posYPx: s.posYPx + (s.heightPx - h) * back(north),
          widthPx: w,
          heightPx: h,
        }
      },
      0,
    )
  }

  const onMouseDown = (e: MouseEvent) => {
    if (!opts.editable()) return
    // a right press in editing selects the picture its menu is about to answer for
    if (e.button === 2 && opts.editing()) {
      const under = hitAt(e.clientX, e.clientY, true)
      const at = under ? targetOf(under) : null
      if (at) selectNow(at)
      return
    }
    if (e.button !== 0) return
    const editing = opts.editing()
    // from the body only a double-click reaches a header picture, and only one
    // drawn in front of the text: a behind-text one leaves the word under it to the body
    if (!editing && e.detail < 2) {
      // a click elsewhere drops a selection still waiting for header editing
      if (awaitingOpen) select(null)
      return
    }
    const el = hitAt(e.clientX, e.clientY, editing)
    const target = el ? targetOf(el) : null
    if (!el || !target) {
      if (editing) select(null)
      return
    }
    // keeps the focus where it is: in header editing the strip editor stays open
    e.preventDefault()
    e.stopPropagation()
    if (!editing) {
      swallowDblClick = true
      awaitingOpen = true
      select(target)
      opts.open(target.kind, target.pageIdx)
      return
    }
    select(target)
    if (!target.fixed) startMove(e, el, target)
  }
  const onDblClick = (e: MouseEvent) => {
    const opened = swallowDblClick
    swallowDblClick = false
    if (!opened) {
      if (!selected || !opts.editing() || !opts.editable()) return
      if (!hitAt(e.clientX, e.clientY, true)) return
    }
    e.preventDefault()
    e.stopPropagation()
    if (!opened && !selected?.fixed) opts.onDoubleClick()
  }
  const onHover = (e: MouseEvent) => {
    if (e.buttons) return
    const hit = opts.editing() && opts.editable() ? hitAt(e.clientX, e.clientY, true) : null
    // only one that can be moved shows it
    root.classList.toggle('hf-float-hover', hit != null && !targetOf(hit)?.fixed)
  }
  const onKey = (e: KeyboardEvent) => {
    // Escape gives up a running drag, not the selection
    if (pointerDragRunning()) return
    // in a field of the Format Picture pane Escape drops what is typed there
    if ((e.target as Element | null)?.closest?.('.picture-format-pane')) return
    if (e.key === 'Escape' && selected) select(null)
    // the caret behind the selected picture must not type a tab
    if (e.key === 'Tab' && selected && (e.target as Element | null)?.closest?.('.ProseMirror')) {
      e.preventDefault()
      e.stopImmediatePropagation()
    }
  }

  root.addEventListener('mousedown', onMouseDown, true)
  root.addEventListener('dblclick', onDblClick, true)
  root.addEventListener('mousemove', onHover)
  window.addEventListener('keydown', onKey, true)
  return () => {
    cancelAnimationFrame(raf)
    selected = null
    shown = null
    watch()
    root.removeEventListener('mousedown', onMouseDown, true)
    root.removeEventListener('dblclick', onDblClick, true)
    root.removeEventListener('mousemove', onHover)
    window.removeEventListener('keydown', onKey, true)
    root.classList.remove('hf-float-hover')
    frame?.remove()
  }
}
