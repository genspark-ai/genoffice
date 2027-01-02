/** The arrow keys on a floating picture: it moves by the step an object on a slide moves by. */
import { closeHistory } from '@tiptap/pm/history'
import type { Node as PmNode } from '@tiptap/pm/model'
import { NodeSelection, type Transaction } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { gridNudge } from './drawing-grid'
import { atDrawnPlace } from './moved-box'
import { movedAttrs, objectBox, pageFrame, pageZoom } from './object-align'
import { groupMates, keepObjectSelection, selectedObjectPositions } from './object-multi-select'
import {
  imageDropPages,
  imageParagraphAnchors,
  placeImageDrop,
  settleDroppedImage,
} from './extensions'
import {
  isOfferedFrameH,
  isOfferedFrameV,
  measureFrameOrigins,
  pictureLayoutFacts,
  placedOffsetPx,
  restatedOffset,
} from './picture-layout'

const EMU_PER_PX = 9525
const STEPS: Record<string, readonly [x: -1 | 0 | 1, y: -1 | 0 | 1]> = {
  ArrowLeft: [-1, 0],
  ArrowRight: [1, 0],
  ArrowUp: [0, -1],
  ArrowDown: [0, 1],
}

/** the picture with offsets of its own, where it stands: a move counts on from them */
function withOwnOffsets(view: EditorView, pos: number, node: PmNode, across: boolean): PmNode {
  const a = node.attrs
  const emu = (px: number) => Math.round(px * EMU_PER_PX)
  if (node.type.name === 'docInlineImage') {
    // text beside it starts at its anchor line: a place on the page is counted from there once moved
    const beside = a.wrap !== 'front' && a.wrap !== 'behind'
    const fromPage = beside && (a.relV === 'page' || a.relV === 'margin')
    if (a.offsetXEmu != null && a.offsetYEmu != null && !fromPage) return node
    const box = objectBox(view, pos)
    const host = view.nodeDOM(view.state.doc.resolve(pos).before())
    if (!box || !(host instanceof HTMLElement)) return node
    const origin = host.getBoundingClientRect()
    const zoom = pageZoom()
    return node.type.create(
      {
        ...a,
        offsetXEmu: a.offsetXEmu ?? emu((box.left - origin.left) / zoom),
        offsetYEmu:
          a.offsetYEmu != null && !fromPage ? a.offsetYEmu : emu((box.top - origin.top) / zoom),
        relV: fromPage ? null : a.relV,
      },
      null,
      node.marks,
    )
  }
  if (a.textboxes) return across ? atDrawnPlace(node, view.nodeDOM(pos)) : node
  if (a.blockType !== 'image') return node
  const { frame } = pictureLayoutFacts(false, a)
  if (a.imageOffsetXEmu != null && a.imageOffsetYEmu != null && frame.v === 'paragraph') return node
  const at = placedOffsetPx(view, pos)
  if (!at) return node
  // one over or under the text can be drawn away from the place its alignment names
  const over = a.imageWrap === 'front' || a.imageWrap === 'behind'
  const box = over && a.imageOffsetYEmu == null ? objectBox(view, pos) : null
  const area = box && pageFrame(view, box, frame.v !== 'page', pageZoom())
  if (box && area) at.y = (box.top - area.top) / pageZoom()
  // counted from its paragraph the page draws the move at once; a place on the page waits for the
  // pages to be laid out again
  const { h, v } = measureFrameOrigins(view, pos)
  const x = h && isOfferedFrameH(frame.h) ? restatedOffset(at.x, frame.h, 'column', h) : null
  const y = v && isOfferedFrameV(frame.v) ? restatedOffset(at.y, frame.v, 'paragraph', v) : null
  return node.type.create(
    {
      ...a,
      imageOffsetXEmu: emu(x ?? at.x),
      imageOffsetYEmu: emu(y ?? at.y),
      ...(x === null ? {} : { imageRelH: null }),
      ...(y === null ? {} : { imageRelV: null }),
    },
    null,
    node.marks,
  )
}

/**
 * Text wraps a picture from its anchor down: one moved above it is anchored to the paragraph it
 * reaches, as by a drag. Gives where it stands then, client px; null when it keeps its anchor.
 */
function anchorAbove(
  view: EditorView,
  tr: Transaction,
  pos: number,
  dx: number,
  dy: number,
): { pos: number; left: number; top: number } | null {
  const node = tr.doc.nodeAt(pos)
  const dom = view.nodeDOM(pos)
  const box = objectBox(view, pos)
  if (!node || !box || !(dom instanceof HTMLElement) || node.attrs.blockType !== 'image')
    return null
  const { imageWrap, imageOffsetYEmu, imageRelV, imageAnchorLocked, blockRevision } = node.attrs
  if (imageWrap === 'front' || imageWrap === 'behind' || imageRelV || Number(imageOffsetYEmu) >= 0)
    return null
  if (imageAnchorLocked || blockRevision) return null
  const zoom = pageZoom()
  const left = box.left + dx * zoom
  const { anchor, top } = placeImageDrop(
    imageParagraphAnchors(view, pos, dom),
    left,
    box.top + dy * zoom,
    box.height,
    imageDropPages(view.dom, zoom),
    zoom,
  )
  if (!anchor || anchor.pos >= pos) return null
  const y = Math.round(((top - anchor.rect.top) / zoom) * EMU_PER_PX)
  const moved = node.type.create({ ...node.attrs, imageOffsetYEmu: y }, null, node.marks)
  tr.delete(pos, pos + node.nodeSize).insert(anchor.pos, moved)
  tr.setSelection(NodeSelection.create(tr.doc, anchor.pos))
  return { pos: anchor.pos, left, top }
}

/** `follows`: the press before this one of a key held down, whose undo step it joins */
function nudge(
  view: EditorView,
  positions: number[],
  dx: number,
  dy: number,
  follows: Transaction | null,
): Transaction {
  const { state } = view
  const zoom = pageZoom()
  const tr = state.tr
  if (follows) tr.setMeta('appendedTransaction', follows)
  else closeHistory(tr)
  for (const pos of positions) {
    const node = state.doc.nodeAt(pos)
    const box = objectBox(view, pos)
    if (!node) continue
    const area = box && pageFrame(view, box, true, zoom)
    const middle = box ? box.left + box.width / 2 + dx * zoom : 0
    const side = !area ? null : middle > area.left + area.width / 2 ? 'right' : 'left'
    const next = movedAttrs(withOwnOffsets(view, pos, node, dx !== 0), dx, dy, side)
    // a band across the text cannot rise above its anchor line
    if (next.wrap === 'topBottom') next.offsetYEmu = Math.max(0, Number(next.offsetYEmu))
    tr.setNodeMarkup(pos, undefined, next)
  }
  keepObjectSelection(tr, state)
  const landed = positions.length === 1 ? anchorAbove(view, tr, positions[0], dx, dy) : null
  view.dispatch(tr)
  if (landed) settleDroppedImage(view, landed.pos, landed.left, landed.top, zoom)
  return tr
}

/** Handles the arrow keys pressed on the floating picture at `pos`, together with what is selected with it. */
export function pictureNudger(): (view: EditorView, pos: number, event: KeyboardEvent) => boolean {
  let last: Transaction | null = null
  return (view, pos, event) => {
    const step = STEPS[event.key]
    if (!step || event.shiftKey || event.altKey) return false
    const { state } = view
    const node = state.doc.nodeAt(pos)
    if (!(node?.type.name === 'docInlineImage' ? node.attrs.wrap : node?.attrs.imageWrap))
      return false
    const [ux, uy] = step
    const dir = ux + uy > 0 ? 1 : -1
    const el = view.nodeDOM(pos)
    const box = objectBox(view, pos)
    // one screen pixel; the grid's next line while objects snap to it, unless Command or Control is held
    const onGrid =
      el instanceof Element && box && !event.metaKey && !event.ctrlKey
        ? gridNudge(el, box, ux ? 'x' : 'y', dir)
        : null
    const by = onGrid ?? dir / pageZoom()
    const positions = groupMates(state.doc, selectedObjectPositions(state))
    last = nudge(
      view,
      positions.length > 0 ? positions : [pos],
      ux ? by : 0,
      uy ? by : 0,
      event.repeat ? last : null,
    )
    return true
  }
}
