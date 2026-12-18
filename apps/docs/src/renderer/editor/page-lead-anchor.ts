import type { EditorView } from '@tiptap/pm/view'
import type { PageLead } from '../pagination-cuts'
import {
  anchorElement,
  domLineRects,
  lineStartAnchor,
  nextLineAnchor,
  outerTableRows,
  type DomLineRect,
  type DomLineRectsFn,
  type LineAnchor,
} from '../pagination-lines'

interface PageLeadAnchor {
  /** Absolute position in the authored model. Nested-table overlays have no position. */
  pos?: number
  row?: HTMLElement
  rowCount?: number
  anchor?: LineAnchor
  overlay?: true
}

function localPosition(view: EditorView, node: Node, offset: number): number | undefined {
  try {
    const pos = view.posAtDOM(node, offset)
    return pos >= 0 ? pos : undefined
  } catch {
    // A replaced node view can retire the measured anchor before publication.
    return undefined
  }
}

function beforeElement(view: EditorView, element: Element): number | undefined {
  const parent = element.parentNode
  if (parent)
    return localPosition(view, parent, Array.prototype.indexOf.call(parent.childNodes, element))
}

function positionOfAnchor(view: EditorView, anchor: LineAnchor) {
  return anchor.node instanceof Element
    ? beforeElement(view, anchor.node)
    : localPosition(view, anchor.node, anchor.charOffset)
}

/** Paint only proves that the first ink at a cut has a model
 * representation. Exact character placement belongs to caret navigation. */
export function retainTablePaintLeads(
  view: EditorView,
  element: HTMLElement,
  rects: readonly DomLineRect[] = domLineRects(element, 1),
) {
  return rects.map((line) => ({
    offset: line.offset,
    mapped: hasRetainedTableAnchor(view, line.node),
  }))
}

export function hasRetainedTableAnchor(view: EditorView, node: Text | Element) {
  const lead = { node, charOffset: 0 }
  return (
    !anchorElement(lead)?.closest('.doc-nested-table') && positionOfAnchor(view, lead) !== undefined
  )
}

export function modelTableRowPosition(view: EditorView, row: Element, sourceFrom: number) {
  const pos = localPosition(view, row, 0)
  if (pos === undefined) return
  const inside = view.state.doc.resolve(pos)
  for (let d = inside.depth; d > 0; d--)
    if (inside.node(d).type.name === 'docTableRow') return sourceFrom + inside.before(d)
}

/**
 * Resolve an interior page turn against the measured DOM of its block.
 * A measurement window starts at sourceFrom. Its view positions are local.
 */
export function locatePageLead(
  view: EditorView,
  element: HTMLElement,
  lead: PageLead,
  zoom: number,
  rectsOf?: DomLineRectsFn,
  sourceFrom = 0,
): PageLeadAnchor {
  const result: PageLeadAnchor = {}
  if (lead.kind === 'tail' || !view.dom.contains(element)) return result
  if (lead.kind === 'block') {
    const pos = element.parentNode === view.dom ? beforeElement(view, element) : undefined
    if (pos !== undefined) result.pos = sourceFrom + pos
    return result
  }
  if (lead.kind === 'row' || lead.kind === 'cell') {
    const rows = outerTableRows(element)
    result.row = rows[lead.row ?? -1]
    result.rowCount = rows.length
    if (lead.kind === 'row') {
      if (!result.row) return result
      result.pos = modelTableRowPosition(view, result.row, sourceFrom)
      return result
    }
  }
  const offset = lead.lineOffset ?? 0
  const anchor =
    (lead.kind === 'line' && lineStartAnchor(element, offset, zoom, rectsOf)) ||
    nextLineAnchor(element, offset, zoom, rectsOf)
  if (!anchor) return result
  result.anchor = anchor
  if (lead.kind === 'cell' && anchorElement(anchor)?.closest('.doc-nested-table')) {
    result.overlay = true
    return result
  }
  // An image-only line starts before its atom, never inside the atom's DOM.
  const local = positionOfAnchor(view, anchor)
  if (local !== undefined) result.pos = sourceFrom + local
  return result
}
