import type { Transaction } from '@tiptap/pm/state'
import { NodeSelection } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { imageDropPages, imageParagraphAnchors, placeImageDrop } from './extensions'
import { pageFrame, pageZoom } from './object-align'

const EMU_PER_PX = 9525

/** where a preset stands in the room its frame leaves the picture */
export const alongRoom = (place: unknown, room: number): number =>
  place === 'center' ? room / 2 : place === 'right' || place === 'bottom' ? room : 0

/**
 * `tr` leaves a picture block, selected, at a place measured from the page or its margins; `from`
 * is where the picture stands now. The page cannot draw that place everywhere the file can: text
 * wraps a picture from its anchor down, so one placed above its anchor takes an anchor up there,
 * as a drag gives it; and one over or under the text is drawn from offsets only.
 */
export function settlePagePlace(view: EditorView, tr: Transaction, from: number): Transaction {
  const at = tr.selection.from
  const node = tr.doc.nodeAt(at)
  if (!node || node.attrs.blockType !== 'image') return tr
  const { imageWrap, imageRelV, imagePosH, imagePosV, imageOffsetYEmu } = node.attrs
  if (!imageWrap || (imageRelV !== 'margin' && imageRelV !== 'page')) return tr
  const now = view.state.doc.nodeAt(from)
  const dom = view.nodeDOM(from)
  const inline = now?.type.name === 'docInlineImage'
  const host = inline ? view.nodeDOM(view.state.doc.resolve(from).before(1)) : dom
  if (!(host instanceof HTMLElement) || !(dom instanceof HTMLElement)) return tr
  const zoom = pageZoom()
  const rect = host.getBoundingClientRect()
  // a wrapped block stands below its anchor by its margin
  const lead = inline ? 0 : Math.max(0, parseFloat(getComputedStyle(host).marginTop) || 0)
  const anchorTop = rect.top - lead * zoom
  const spot = { left: rect.left, top: rect.top, width: 0, height: 0 }
  const frame = pageFrame(view, spot, imageRelV === 'margin', zoom)
  if (!frame || !(frame.height > 0)) return tr
  const width = Number(node.attrs.imageWidthPx) || 0
  const height = Number(node.attrs.imageHeightPx) || 0
  const y =
    imageOffsetYEmu != null
      ? Number(imageOffsetYEmu) / EMU_PER_PX
      : alongRoom(imagePosV, frame.height / zoom - height)

  if (imageWrap === 'front' || imageWrap === 'behind') {
    if (imageOffsetYEmu != null || !imagePosV || imagePosV === 'top') return tr
    const x = alongRoom(imagePosH, frame.width / zoom - width)
    tr.setNodeMarkup(at, undefined, {
      ...node.attrs,
      imageOffsetXEmu: Math.round(x * EMU_PER_PX),
      imageOffsetYEmu: Math.round(y * EMU_PER_PX),
    })
    return tr.setSelection(NodeSelection.create(tr.doc, at))
  }

  const top = frame.top + y * zoom
  if (anchorTop <= top + 1 || node.attrs.imageAnchorLocked || node.attrs.blockRevision) return tr
  const anchors = imageParagraphAnchors(view, inline ? -1 : from, dom)
  const body = pageFrame(view, spot, true, zoom)
  // the page's first line can start a little above its text area
  const first =
    body && top <= body.top + 1
      ? anchors.find((a) => a.rect.top >= body.top - 24 * zoom && a.rect.bottom > body.top)
      : undefined
  const anchor =
    first ??
    placeImageDrop(anchors, rect.left, top, height * zoom, imageDropPages(view.dom, zoom), zoom)
      .anchor
  const to = anchor ? tr.mapping.map(anchor.pos, -1) : at
  if (to >= at) return tr
  tr.delete(at, at + node.nodeSize).insert(to, node)
  return tr.setSelection(NodeSelection.create(tr.doc, to))
}
