import type { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'

export interface Box {
  left: number
  top: number
  right: number
  bottom: number
}

interface Size {
  width: number
  height: number
}

/** clear of the handles, which reach 5px into the picture */
const INSET = 10

/**
 * The Ask AI button of a selected picture: in the bottom right corner of the
 * part of it on screen, clear of its handles. For a picture whose middle the
 * button would cover, or turned so that its corner is elsewhere, it stands to
 * the right of it, or centered right below where that side is `taken` or has
 * no room. Null where its place is scrolled out of view.
 */
export function pictureTriggerSpot(
  picture: Box,
  size: Size,
  port: Box,
  turned = false,
  taken: (spot: Box) => boolean = () => false,
  /** the grip that turns the picture */
  grip: Box | null = null,
): { left: number; top: number } | null {
  const needW = size.width + 2 * INSET
  const needH = size.height + 2 * INSET
  const holds = (b: Box) => b.right - b.left >= needW && b.bottom - b.top >= needH
  const middleFree = picture.bottom - picture.top >= 2 * (size.height + INSET)
  const clear = (spot: Box) => !grip || !meets(grip, spot)
  if (!turned && middleFree && holds(picture)) {
    const shown = {
      left: Math.max(picture.left, port.left),
      top: Math.max(picture.top, port.top),
      right: Math.min(picture.right, port.right),
      bottom: Math.min(picture.bottom, port.bottom),
    }
    if (!holds(shown)) return null
    const right = shown.right - INSET
    const bottom = shown.bottom - INSET
    const corner = { left: right - size.width, top: bottom - size.height, right, bottom }
    if (clear(corner)) return { left: corner.left, top: corner.top }
  }
  const beside = {
    left: picture.right + INSET,
    top: picture.bottom - size.height,
    right: picture.right + INSET + size.width,
    bottom: picture.bottom,
  }
  const inView =
    beside.left >= port.left &&
    beside.right <= port.right &&
    beside.top >= port.top &&
    beside.bottom <= port.bottom
  if (inView && clear(beside) && !taken(beside)) return { left: beside.left, top: beside.top }
  const seen = picture.right > port.left && picture.left < port.right
  const center = (picture.left + picture.right - size.width) / 2
  const left = Math.max(port.left, Math.min(center, port.right - size.width))
  const under = (top: number) => ({
    left,
    top,
    right: left + size.width,
    bottom: top + size.height,
  })
  let below = under(picture.bottom + INSET)
  if (grip && !clear(below)) below = under(grip.bottom + INSET)
  if (!seen || below.top < port.top || below.bottom > port.bottom) return null
  return { left, top: below.top }
}

export interface SelectedPictureBox extends Box {
  el: HTMLElement
  /** turned by other than a quarter: its corners are not the box's */
  turned: boolean
}

/** where the selected picture shows, as its frame draws it */
export function selectedPictureBox(editor: Editor): SelectedPictureBox | null {
  const { selection } = editor.state
  const dom = editor.view.nodeDOM(selection.from)
  if (!(dom instanceof HTMLElement) || !(selection instanceof NodeSelection)) return null
  const el = dom.matches('img') ? dom : dom.querySelector<HTMLElement>('.doc-img-wrap, img')
  if (!el) return null
  const { attrs } = selection.node
  const turned = Number(attrs.rotDeg ?? attrs.imageRotDeg ?? 0) % 90 !== 0
  const { left, top, right, bottom } = el.getBoundingClientRect()
  if (!(right > left) || !(bottom > top)) return null
  const box = { el, turned, left, top, right, bottom }
  // the frame of a turned picture block stays upright; the picture reaches past it
  const img = turned && !el.matches('.doc-img-crop') ? el.querySelector('img') : null
  if (img) {
    const r = img.getBoundingClientRect()
    box.left = Math.min(left, r.left)
    box.right = Math.max(right, r.right)
    box.bottom = Math.max(bottom, r.bottom)
  }
  return box
}

const meets = (a: Box, b: Box) =>
  a.left < b.right && a.right > b.left && a.top < b.bottom && a.bottom > b.top

/** whether the document has text or another picture where the button would stand */
export function spotTaken(editor: Editor, picture: HTMLElement, spot: Box): boolean {
  for (const block of Array.from(editor.view.dom.children)) {
    if (!meets(block.getBoundingClientRect(), spot)) continue
    const images = Array.from(block.querySelectorAll('img'))
    if (images.some((i) => !picture.contains(i) && meets(i.getBoundingClientRect(), spot)))
      return true
    const texts = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
    const range = document.createRange()
    while (texts.nextNode()) {
      if (!texts.currentNode.textContent?.trim() || picture.contains(texts.currentNode)) continue
      range.selectNodeContents(texts.currentNode)
      if (Array.from(range.getClientRects()).some((line) => meets(line, spot))) return true
    }
  }
  return false
}

/** the window's part the document shows in, less the Format Picture pane where it lies over it */
export function documentPort(): Box {
  const scroller = document.querySelector('.editor-scroll')?.getBoundingClientRect()
  const pane = document.querySelector('.picture-format-pane')?.getBoundingClientRect()
  const right = scroller?.right ?? window.innerWidth
  return {
    left: scroller?.left ?? 0,
    top: scroller?.top ?? 0,
    right: pane && pane.width > 0 ? Math.min(right, pane.left) : right,
    bottom: scroller?.bottom ?? window.innerHeight,
  }
}
