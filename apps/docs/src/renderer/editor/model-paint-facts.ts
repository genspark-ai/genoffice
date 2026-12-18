import type { Decoration } from '@tiptap/pm/view'
import { outerTableRows, type DomLineRect } from '../pagination-lines'
import { anchorShiftPx } from '../pagination-measure'
import type { MountedModelWindow } from './model-measure-window'
import { locatePageLead, modelTableRowPosition, retainTablePaintLeads } from './page-lead-anchor'
import { measureTableHeader, type TableHeaderGeometry } from './viewport-table-header'

export interface Span {
  from: number
  to: number
  through: number
  attrs: Record<string, string>
  inline: boolean
}
export type SourceRange = { from: number; to: number }
export type CellChildren = (SourceRange | undefined)[][]

function mappedChild(window: MountedModelWindow, el: Element): SourceRange | undefined {
  try {
    const parent = el.parentNode!
    const pos = window.view.posAtDOM(parent, Array.prototype.indexOf.call(parent.childNodes, el))
    const node = window.view.state.doc.nodeAt(pos)
    if (!node || window.view.nodeDOM(pos) !== el) return
    const from = window.sourceFrom + pos
    return { from, to: from + node.nodeSize }
  } catch {
    return undefined
  }
}

export function mappedRow(window: MountedModelWindow, row: Element): CellChildren {
  return Array.from(row.children, (cell) =>
    Array.from(cell.children, (el) => mappedChild(window, el)),
  )
}

/** The pinned PM Decoration stores its resolved DOM attributes on its type. */
export function paintSpans(
  window: MountedModelWindow,
  from: number,
  to: number,
  requireContained = false,
): Span[] | string {
  const spans: Span[] = []
  let widget: string | undefined
  let crossesBlock = false
  window.view.someProp('decorations', (provider) => {
    provider(window.view.state)?.forEachSet((set) => {
      for (const span of set.find(from, to)) {
        const local = span as Decoration & {
          inline: boolean
          type: { attrs?: Record<string, string> }
        }
        if (span.from === span.to) {
          const side = span.spec.side ?? 0
          if ((span.from > from || side >= 0) && (span.from < to || side < 0))
            widget = String(span.spec.key ?? 'unkeyed widget')
          continue
        }
        if (!local.type.attrs || span.from >= to || span.to <= from) continue
        if (requireContained && (span.from < from || span.to > to)) crossesBlock = true
        const start = Math.max(span.from, from) + window.sourceFrom
        const end = Math.min(span.to, to) + window.sourceFrom
        spans.push({
          from: start,
          to: end,
          through: end,
          inline: local.inline,
          attrs: { ...local.type.attrs },
        })
      }
    })
  })
  if (widget) return `Page contains a widget requiring its own paint representation: ${widget}`
  if (crossesBlock) return 'Decoration crosses a retained block boundary'
  spans.sort((a, b) => a.from - b.from)
  for (let i = 1; i < spans.length; i++)
    spans[i].through = Math.max(spans[i].through, spans[i - 1].through)
  return spans
}

export function naturalLeftOf(window: MountedModelWindow) {
  const cs = getComputedStyle(window.view.dom)
  return (
    window.view.dom.getBoundingClientRect().left +
    (parseFloat(cs.borderLeftWidth) || 0) +
    (parseFloat(cs.paddingLeft) || 0)
  )
}

/** All facts are authored positions, style attributes or unscaled pixels.
 * This output never owns an EditorView or any of its DOM. */
export interface ModelBlockPaint {
  nodeSize: number
  box: { left: number; width: number; height: number }
  topShift: number
  spans: readonly Span[]
  tocLeaders?: (number | null)[]
  table?: {
    rows: CellChildren[]
    rowLeads: (number | undefined)[]
    rowBounds?: readonly { top: number; bottom: number; extra: number; chrome: string }[]
    lines: ReturnType<typeof retainTablePaintLeads>
    header?: TableHeaderGeometry
  }
}

export function tocLeadersOf(el: HTMLElement) {
  const leaders = Array.from(el.querySelectorAll<HTMLElement>('.doc-toc-tail'), (tail) => {
    const gap = parseFloat(tail.style.getPropertyValue('--doc-toc-gap'))
    return Number.isFinite(gap) ? gap : null
  })
  if (leaders.some((gap) => gap !== null)) return leaders
}

export function captureModelBlockPaint(
  window: MountedModelWindow,
  sourcePos: number,
  naturalLeft = naturalLeftOf(window),
  rect?: DOMRect,
  tableInk?: readonly DomLineRect[],
): ModelBlockPaint | undefined {
  const pos = sourcePos - window.sourceFrom
  const { view } = window
  const node = view.state.doc.nodeAt(pos)
  const el = view.nodeDOM(pos)
  if (!node || !(el instanceof HTMLElement) || el.parentNode !== view.dom) return
  if (!node.isTextblock && !(el instanceof HTMLTableElement)) return
  const spans = paintSpans(window, pos, pos + node.nodeSize, true)
  if (typeof spans === 'string') return
  const box = rect ?? el.getBoundingClientRect()
  const lead = locatePageLead(
    view,
    el,
    { block: 0, kind: 'block' },
    1,
    undefined,
    window.sourceFrom,
  )
  if (lead.pos !== sourcePos) return
  const tableRows = el instanceof HTMLTableElement ? outerTableRows(el) : undefined
  const rowBounds =
    tableRows &&
    el.querySelector(':scope > colgroup')?.childElementCount &&
    getComputedStyle(el).tableLayout === 'fixed'
      ? tableRows.map((row) => {
          const bounds = row.getBoundingClientRect()
          return {
            top: bounds.top - box.top,
            bottom: bounds.bottom - box.top,
            extra: Number(row.dataset.splitExtra) || 0,
            chrome: getComputedStyle(row.firstElementChild ?? row).getPropertyValue(
              '--doc-row-chrome',
            ),
          }
        })
      : undefined
  return {
    nodeSize: node.nodeSize,
    box: { left: box.left - naturalLeft, width: box.width, height: box.height },
    topShift: anchorShiftPx(el),
    spans,
    tocLeaders: tocLeadersOf(el),
    ...(tableRows &&
      el instanceof HTMLTableElement && {
        table: {
          rows: tableRows.map((row) => mappedRow(window, row)),
          rowLeads: tableRows.map((row) => modelTableRowPosition(view, row, window.sourceFrom)),
          rowBounds: rowBounds?.every(
            ({ top, bottom }, i) =>
              top <= bottom &&
              (!i || (top >= rowBounds[i - 1].top && bottom >= rowBounds[i - 1].bottom)),
          )
            ? rowBounds
            : undefined,
          lines: retainTablePaintLeads(view, el, tableInk),
          header: tableRows[0]?.dataset.repeatHeader === '1' ? measureTableHeader(el) : undefined,
        },
      }),
  }
}
