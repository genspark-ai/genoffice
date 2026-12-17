/**
 * Moving a w:framePr frame with the mouse, as in Word: the frame the caret is
 * in shows its border, and a drag that starts on the border carries the frame
 * to where it is let go. The frame's paragraphs re-anchor to the paragraph the
 * drop lands in and the offsets (w:x / w:y) are rewritten against it.
 */
import { Extension } from '@tiptap/core'
import type { ParaFrame } from '@genoffice/docx-engine'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, TextSelection, type Transaction } from '@tiptap/pm/state'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'
import { TWIPS_PER_PX } from './anchor-geometry'
import { imageDropPages, placeImageDrop, type ImageParagraphAnchor } from './extensions'
import { PAST_CLASS, frameGroups } from './frame-group'
import { frameTextSide, type FrameTextSide } from './para-frame'

export const ACTIVE_CLASS = 'doc-frame-active'
const EDGE_HOVER_CLASS = 'doc-frame-edge-hover'
const GHOST_CLASS = 'doc-frame-drag-ghost'

/** the border band, client px: this far outside the box and this far inside it */
const EDGE_OUT = 6
const EDGE_IN = 3

interface Box {
  left: number
  top: number
  right: number
  bottom: number
}

export function onFrameEdge(box: Box, x: number, y: number): boolean {
  const within = (grow: number) =>
    x >= box.left - grow && x <= box.right + grow && y >= box.top - grow && y <= box.bottom + grow
  return within(EDGE_OUT) && !within(-EDGE_IN)
}

function parseFrame(node: ProseMirrorNode | null | undefined): ParaFrame | null {
  if (!node?.isTextblock || !node.attrs.frame) return null
  try {
    const f = JSON.parse(String(node.attrs.frame)) as ParaFrame
    return f && f.wTwips > 0 ? f : null
  } catch {
    return null
  }
}

/** positions of the paragraphs sharing the frame of the paragraph at `pos` */
export function frameMembersAt(doc: ProseMirrorNode, pos: number): number[] {
  if (!parseFrame(doc.nodeAt(pos))) return []
  return frameGroups(doc).find((g) => g.members.includes(pos))?.members ?? [pos]
}

/** the frame paragraph the selection's head is in */
function activeFramePos(doc: ProseMirrorNode, head: number): number | null {
  const $head = doc.resolve(head)
  for (let d = $head.depth; d > 0; d--) {
    if (parseFrame($head.node(d))) return $head.before(d)
  }
  return null
}

export interface FrameDrop {
  /** how far the frame moved, twips */
  dxTwips: number
  dyTwips: number
  /** where the frame sat before the drag, from its horizontal anchor's edge */
  shownXTwips: number
  /** the frame's top from its vertical anchor's edge after the drop; undefined = stays where it is anchored */
  yTwips?: number
}

/** the frame after a drag: a moved axis is placed by its offset, no longer by an alignment */
export function droppedFrame(frame: ParaFrame, drop: FrameDrop): ParaFrame {
  const next: ParaFrame = { ...frame }
  if (Math.abs(drop.dxTwips) >= TWIPS_PER_PX) {
    next.xTwips = Math.round((frame.xAlign ? drop.shownXTwips : frame.xTwips) + drop.dxTwips)
    delete next.xAlign
  }
  if (drop.yTwips !== undefined) {
    // w:y="0" means "not positioned": the top of the anchor is 1
    next.yTwips =
      frame.vAnchor === 'text' ? Math.max(1, Math.round(drop.yTwips)) : Math.round(drop.yTwips)
    delete next.yAlign
  }
  return next
}

function memberEls(view: EditorView, members: number[]): HTMLElement[] {
  const els: HTMLElement[] = []
  for (const pos of members) {
    const dom = view.nodeDOM(pos)
    if (dom instanceof HTMLElement && !dom.classList.contains(PAST_CLASS)) els.push(dom)
  }
  return els
}

function unionBox(els: HTMLElement[]): Box | null {
  let box: Box | null = null
  for (const el of els) {
    const r = el.getBoundingClientRect()
    if (!(r.width > 0)) continue
    box = box
      ? {
          left: Math.min(box.left, r.left),
          top: Math.min(box.top, r.top),
          right: Math.max(box.right, r.right),
          bottom: Math.max(box.bottom, r.bottom),
        }
      : { left: r.left, top: r.top, right: r.right, bottom: r.bottom }
  }
  return box
}

interface Grab {
  members: number[]
  box: Box
}

/** the frame whose border is under the pointer: the one pressed on, else the one the caret is in */
function grabAt(view: EditorView, event: MouseEvent): Grab | null {
  const { doc, selection } = view.state
  const tries: number[] = []
  const el = (event.target as HTMLElement | null)?.closest?.('.doc-para-frame')
  if (el instanceof HTMLElement && view.dom.contains(el)) {
    try {
      tries.push(view.posAtDOM(el, 0) - 1)
    } catch {
      /* not a node of this view */
    }
  }
  const active = activeFramePos(doc, selection.head)
  if (active !== null) tries.push(active)
  for (const pos of tries) {
    if (pos < 0) continue
    const members = frameMembersAt(doc, pos)
    const box = members.length ? unionBox(memberEls(view, members)) : null
    if (box && onFrameEdge(box, event.clientX, event.clientY)) return { members, box }
  }
  return null
}

function zoomOf(): number {
  const el = document.querySelector('.doc-zoom') as HTMLElement | null
  return el ? parseFloat(getComputedStyle(el).zoom || '1') || 1 : 1
}

/** sibling text blocks the frame can re-anchor to, measured with the frame out of the layout */
function dropAnchors(view: EditorView, grab: Grab, els: HTMLElement[]): ImageParagraphAnchor[] {
  const { doc } = view.state
  const $first = doc.resolve(grab.members[0])
  const parent = $first.parent
  const start = $first.start()
  const anchors: ImageParagraphAnchor[] = []
  const prior = els.map((el) => el.style.display)
  for (const el of els) el.style.display = 'none'
  try {
    parent.forEach((node, offset) => {
      const pos = start + offset
      if (!node.isTextblock || grab.members.includes(pos) || node.attrs.invisibleMarker) return
      const dom = view.nodeDOM(pos)
      if (!(dom instanceof HTMLElement)) return
      const rect = dom.getBoundingClientRect()
      if (rect.width > 0) anchors.push({ pos, node, dom, rect })
    })
  } finally {
    els.forEach((el, i) => (el.style.display = prior[i]))
  }
  return anchors
}

function startFrameDrag(view: EditorView, event: MouseEvent, grab: Grab): void {
  const zoom = zoomOf()
  const startX = event.clientX
  const startY = event.clientY
  const { box } = grab
  let ghost: HTMLDivElement | null = null

  const onMove = (e: MouseEvent) => {
    const dx = e.clientX - startX
    const dy = e.clientY - startY
    if (!ghost && Math.abs(dx) < 3 * zoom && Math.abs(dy) < 3 * zoom) return
    if (!ghost) {
      ghost = document.createElement('div')
      ghost.className = GHOST_CLASS
      ghost.style.width = `${box.right - box.left}px`
      ghost.style.height = `${box.bottom - box.top}px`
      document.body.appendChild(ghost)
    }
    ghost.style.left = `${box.left + dx}px`
    ghost.style.top = `${box.top + dy}px`
  }

  const onUp = (e: MouseEvent) => {
    window.removeEventListener('mousemove', onMove)
    window.removeEventListener('mouseup', onUp)
    if (!ghost) return
    ghost.remove()
    dropFrame(view, grab, e.clientX - startX, e.clientY - startY, zoom)
  }

  window.addEventListener('mousemove', onMove)
  window.addEventListener('mouseup', onUp)
}

/**
 * Moves the frame's paragraphs in front of the anchor paragraph and rewrites
 * each one's frame; returns where the first one ends up.
 */
export function moveFrameMembers(
  tr: Transaction,
  members: number[],
  anchorPos: number | null,
  drop: FrameDrop,
  textSide: FrameTextSide | null,
): number {
  const doc = tr.doc
  const first = members[0]
  const last = members[members.length - 1]
  const end = last + doc.nodeAt(last)!.nodeSize
  // the paragraph after the frame is the one it already anchors to
  let following = end
  for (let n = doc.nodeAt(following); n?.attrs.invisibleMarker; n = doc.nodeAt(following))
    following += n.nodeSize
  let at = first
  if (anchorPos !== null && anchorPos !== following) {
    const slice = doc.slice(first, end)
    tr.delete(first, end)
    at = tr.mapping.map(anchorPos)
    tr.insert(at, slice.content)
  }
  // members keep their offsets inside the moved range, and their own spacing and lock
  for (const member of members) {
    const pos = at + (member - first)
    const node = tr.doc.nodeAt(pos)
    const own = parseFrame(node)
    if (!node || !own) continue
    tr.setNodeMarkup(pos, undefined, {
      ...node.attrs,
      frame: JSON.stringify(droppedFrame(own, drop)),
      frameTextSide: textSide,
    })
  }
  return at
}

function dropFrame(view: EditorView, grab: Grab, dx: number, dy: number, zoom: number): void {
  const { doc } = view.state
  const first = grab.members[0]
  const firstNode = doc.nodeAt(first)
  const frame = parseFrame(firstNode)
  const els = memberEls(view, grab.members)
  if (!frame || !firstNode || els.length === 0) return
  const { box } = grab
  const toTwips = (clientPx: number) => (clientPx / zoom) * TWIPS_PER_PX

  // the column the frame sits in, and the paper edge left of it
  const column = els[0].parentElement
  const columnStyle = column ? getComputedStyle(column) : null
  const columnRect = column?.getBoundingClientRect()
  const columnLeft =
    (columnRect?.left ?? box.left) + (parseFloat(columnStyle?.paddingLeft ?? '') || 0) * zoom
  const columnWidthPx = column
    ? column.clientWidth -
      (parseFloat(columnStyle?.paddingLeft ?? '') || 0) -
      (parseFloat(columnStyle?.paddingRight ?? '') || 0)
    : 0
  const marginLeftPx =
    parseFloat(getComputedStyle(els[0]).getPropertyValue('--doc-margin-left')) || 0
  const fromColumn = frame.hAnchor === 'margin' || frame.hAnchor === 'text'
  const shownXTwips =
    toTwips(box.left - columnLeft) + (fromColumn ? 0 : marginLeftPx * TWIPS_PER_PX)

  const dropLeft = box.left + dx
  let dropTop = box.top + dy
  let anchor: ImageParagraphAnchor | null = null
  let yTwips: number | undefined
  const movedVertically = Math.abs(dy) >= zoom
  if (movedVertically) {
    const pages = imageDropPages(view.dom, zoom)
    const placed = frame.anchorLock
      ? null
      : placeImageDrop(
          dropAnchors(view, grab, els),
          dropLeft,
          dropTop,
          box.bottom - box.top,
          pages,
          zoom,
        )
    anchor = placed?.anchor ?? null
    if (placed) dropTop = placed.top
    if (frame.vAnchor === 'text') {
      yTwips = anchor ? toTwips(dropTop - anchor.rect.top) : frame.yTwips + toTwips(dy)
    } else {
      let page = pages[0]
      for (const p of pages) if (dropTop >= p.paperTop) page = p
      const edge = frame.vAnchor === 'margin' ? page?.bodyTop : page?.paperTop
      yTwips = Number.isFinite(edge) ? toTwips(dropTop - edge!) : frame.yTwips + toTwips(dy)
    }
  }

  const drop: FrameDrop = { dxTwips: toTwips(dx), dyTwips: toTwips(dy), shownXTwips, yTwips }
  const next = droppedFrame(frame, drop)
  const textSide =
    columnWidthPx > 0
      ? frameTextSide(next, {
          widthTwips: columnWidthPx * TWIPS_PER_PX,
          marginLeftTwips: marginLeftPx * TWIPS_PER_PX,
        })
      : (firstNode.attrs.frameTextSide ?? null)

  const tr = view.state.tr
  const at = moveFrameMembers(tr, grab.members, anchor?.pos ?? null, drop, textSide)
  tr.setSelection(TextSelection.near(tr.doc.resolve(at + 1)))
  view.dispatch(tr)
  view.focus()
  if (yTwips !== undefined && next.vAnchor === 'text') settleFrameTop(view, at, dropTop, zoom)
}

/**
 * The anchor rects are a prediction (lines beside the frame reflow once it
 * lands): fold what is left into w:y so the frame rests where it was let go.
 */
function settleFrameTop(view: EditorView, at: number, dropTop: number, zoom: number): void {
  const members = frameMembersAt(view.state.doc, at)
  const box = unionBox(memberEls(view, members))
  const frame = parseFrame(view.state.doc.nodeAt(at))
  if (!box || !frame) return
  const off = ((dropTop - box.top) / zoom) * TWIPS_PER_PX
  if (Math.abs(off) < TWIPS_PER_PX) return
  const yTwips = Math.max(1, Math.round(frame.yTwips + off))
  if (yTwips === frame.yTwips) return
  const tr = view.state.tr
  for (const pos of members) {
    const node = tr.doc.nodeAt(pos)
    const own = parseFrame(node)
    if (node && own)
      tr.setNodeMarkup(pos, undefined, { ...node.attrs, frame: JSON.stringify({ ...own, yTwips }) })
  }
  view.dispatch(tr)
}

export const frameMoveKey = new PluginKey('frameMove')

export const FrameMoveExtension = Extension.create({
  name: 'frameMove',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: frameMoveKey,
        props: {
          decorations(state) {
            const active = activeFramePos(state.doc, state.selection.head)
            if (active === null) return null
            return DecorationSet.create(
              state.doc,
              frameMembersAt(state.doc, active).map((pos) =>
                Decoration.node(pos, pos + state.doc.nodeAt(pos)!.nodeSize, {
                  class: ACTIVE_CLASS,
                }),
              ),
            )
          },
          handleDOMEvents: {
            mousemove(view, event) {
              // a held button is a selection or another drag in progress
              const edge = view.editable && event.buttons === 0 && !!grabAt(view, event)
              view.dom.classList.toggle(EDGE_HOVER_CLASS, edge)
              return false
            },
            mouseleave(view) {
              view.dom.classList.remove(EDGE_HOVER_CLASS)
              return false
            },
            mousedown(view, event) {
              if (event.button !== 0 || !view.editable || event.shiftKey) return false
              const grab = grabAt(view, event)
              if (!grab) return false
              event.preventDefault()
              // the frame under the drag shows its border, as a click in it would
              const inside = activeFramePos(view.state.doc, view.state.selection.head)
              if (inside === null || !grab.members.includes(inside))
                view.dispatch(
                  view.state.tr.setSelection(
                    TextSelection.near(view.state.doc.resolve(grab.members[0] + 1)),
                  ),
                )
              view.focus()
              startFrameDrag(view, event, grab)
              return true
            },
          },
        },
      }),
    ]
  },
})
