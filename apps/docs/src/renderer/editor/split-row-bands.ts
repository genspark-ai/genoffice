import { Decoration, type EditorView } from '@tiptap/pm/view'
import {
  fragmentTargetOffset,
  lineRectAnchor,
  rowSplitRulePage,
  type DomLineRectsFn,
} from '../pagination-lines'

import type { RowFillPatch, RowSplitPatch, RowSplitRule } from '../pagination-types'

export interface SplitRowBand {
  row: HTMLTableRowElement
  /** Screen coordinate of the cut in natural flow. */
  top: number
  height: number
  /** Position the paper as a decoration inside a real row cell. */
  widgetPos: number
  rowOffset: number
  rowHeight: number
  naturalHeight: number
  anchors?: { pos: number; top: number }[]
  fragments?: readonly [RowSplitRule[], RowSplitRule[]]
}

export function splitRowBand(
  view: EditorView,
  row: HTMLTableRowElement,
  top: number,
  height: number,
  zoom: number,
  split: RowSplitPatch | undefined,
  slices: readonly { start: number }[],
  previousPage: number,
  fill?: RowFillPatch,
): SplitRowBand | undefined {
  if (!row.cells.length || view.nodeDOM(before(view, row)) !== row) return
  const naturalHeight = row.getBoundingClientRect().height / zoom
  const rules = (page: number) =>
    split?.rules.filter((rule) => rowSplitRulePage(slices, rule.from) === page) ?? []
  return {
    row,
    naturalHeight,
    rowHeight: fill ? fill.targetPx - (fill.outsideRowPx ?? 0) : naturalHeight,
    fragments: split ? [rules(previousPage), rules(previousPage + 1)] : undefined,
    top,
    height,
    widgetPos: view.posAtDOM(row.cells[0], 0),
    rowOffset: (top - row.getBoundingClientRect().top) / zoom,
  }
}

function before(view: EditorView, el: Element): number {
  const parent = el.parentElement!
  return view.posAtDOM(parent, Array.prototype.indexOf.call(parent.childNodes, el))
}

/** Return the physical translation for the actual source line on its owning
 * fragment. The same hide, clip and dy rules drive the preview and hit testing. */
export function splitCellLineShift(
  cuts: readonly Pick<SplitRowBand, 'top' | 'height' | 'fragments'>[],
  cellIndex: number,
  zoom: number,
) {
  const own = cuts.filter((cut) => cut.fragments)
  const pages = own.length ? [own[0].fragments![0], ...own.map((cut) => cut.fragments![1])] : []
  return (child: number, childTop: number, childHeight: number, top: number, bottom: number) => {
    const mid = (top + bottom) / 2
    const screen = childTop + mid * zoom
    let gapHeight = 0
    for (let i = 0; i < pages.length; i++) {
      const dy = fragmentTargetOffset(pages[i], cellIndex, child, mid, childHeight)
      if (
        dy !== undefined &&
        (i === 0 || screen + dy * zoom >= own[i - 1].top - 1) &&
        (i === own.length || screen + dy * zoom < own[i].top + 1)
      ) {
        return (
          gapHeight +
          dy +
          cuts.reduce(
            (extra, b) => extra + (!own.includes(b) && screen + dy * zoom >= b.top ? b.height : 0),
            0,
          )
        )
      }
      gapHeight += own[i]?.height ?? 0
    }
    // Merges continuing from a preceding row and legacy cuts have no per-cell
    // plan. Preserve their natural lines and keep crossing ink on one sheet.
    return cuts.reduce(
      (sum, cut) =>
        childTop + bottom * zoom > cut.top + 0.5
          ? sum + cut.height + Math.max(0, (cut.top - childTop) / zoom - top)
          : sum,
      0,
    )
  }
}

/** Only the split row grows. Padding reserves that same height in every cell
 * spanning it, so middle/bottom alignment stays at its authored position.
 * Move the actual editable continuation runs into the resulting space. */
export function splitRowDecorations(
  view: EditorView,
  bands: SplitRowBand[],
  zoom: number,
  lines: DomLineRectsFn,
) {
  const rows = new Map<HTMLTableRowElement, number>()
  const cells = new Map<HTMLTableCellElement, SplitRowBand[]>()
  for (const band of bands) {
    const { row, height } = band
    const above = rows.get(row) ?? 0
    band.rowOffset += above
    rows.set(row, above + height)
    const table = row.closest('table')!
    for (const tr of Array.from(table.rows).slice(0, row.rowIndex + 1)) {
      if (tr.classList.contains('page-gap') || tr.classList.contains('page-repeat-header')) continue
      for (const cell of Array.from(tr.cells)) {
        if (tr.rowIndex + (cell.rowSpan || table.rows.length) <= row.rowIndex) continue
        const list = cells.get(cell) ?? []
        list.push(band)
        cells.set(cell, list)
      }
    }
  }
  const out: Decoration[] = []
  function style(
    from: number,
    to: number,
    name: string,
    value: number,
    inline = false,
    extraStyle = '',
  ) {
    const px = Math.round(value * 64) / 64
    if (!px) return
    const attrs = {
      class: 'page-split-' + name,
      style: '--page-split-' + name + ':' + px + 'px;' + extraStyle,
    }
    const spec = { key: name + '-' + to + '-' + px + extraStyle }
    out.push(
      inline ? Decoration.inline(from, to, attrs, spec) : Decoration.node(from, to, attrs, spec),
    )
  }
  for (const [row, extra] of rows) {
    const from = before(view, row)
    style(
      from,
      from + view.state.doc.nodeAt(from)!.nodeSize,
      'row',
      bands.find((band) => band.row === row)!.rowHeight + extra,
    )
  }
  for (const [cell, cuts] of cells) {
    const start = before(view, cell)
    const model = view.state.doc.nodeAt(start)!
    const band = cuts[0]
    const first = view.nodeDOM(start + 1)
    const ref =
      first instanceof HTMLElement
        ? {
            pos: start + 1,
            top: (first.getBoundingClientRect().top - band.top) / zoom,
          }
        : undefined
    if (ref) (band.anchors ??= []).push(ref)
    style(
      start,
      start + model.nodeSize,
      'cell',
      parseFloat(getComputedStyle(cell).paddingBottom) +
        cuts.reduce(
          (sum, b, i) =>
            sum +
            b.height +
            // The slicer can stretch a declared-height row in this same batch.
            // Its new height must not recenter already positioned source lines.
            (i === 0 || cuts[i - 1].row !== b.row ? b.rowHeight - b.naturalHeight : 0),
          0,
        ),
      false,
      ref ? `--page-split-align:var(--page-split-anchor-${ref.pos},0px)` : '',
    )
    const locate = splitCellLineShift(
      cuts.map((cut) =>
        cut.row === cell.parentElement ? cut : { top: cut.top, height: cut.height },
      ),
      cell.cellIndex,
      zoom,
    )
    model.forEach((block, offset, child) => {
      const pos = start + 1 + offset
      const el = view.nodeDOM(pos)
      if (!(el instanceof HTMLElement)) return
      const rect = el.getBoundingClientRect()
      const childHeight = rect.height / zoom
      if (!rect.height) return
      const shift = (top: number, bottom: number) =>
        locate(child, rect.top, childHeight, top, bottom)
      const ink = block.inlineContent ? lines(el, zoom) : []
      const offsets = ink.map((line) => shift(line.offset, line.bottom))
      if (!offsets.length || offsets.every((dy) => dy === offsets[0])) {
        style(pos, pos + block.nodeSize, 'move', offsets[0] ?? shift(0, childHeight))
        return
      }
      let from = pos + 1
      let dy = offsets[0]
      for (let i = 1; i < ink.length; i++) {
        if (offsets[i] === dy) continue
        const a = lineRectAnchor(ink[i], zoom)
        const to =
          a.node instanceof Element ? before(view, a.node) : view.posAtDOM(a.node, a.charOffset)
        if (to > from) style(from, to, 'run', dy, true)
        from = to
        dy = offsets[i]
      }
      if (from < pos + block.nodeSize - 1) style(from, pos + block.nodeSize - 1, 'run', dy, true)
    })
  }
  return out
}

const alignmentSheets = new WeakMap<EditorView, HTMLStyleElement>()
let nextAlignmentScope = 0

// PM can replace the real cells on any update. Keep their offsets in a rule
// that matches the replacements, without making the document inherit them.
function cellAlignmentStyle(view: EditorView): CSSStyleDeclaration {
  let sheet = alignmentSheets.get(view)
  if (!sheet) {
    const scope = String(++nextAlignmentScope)
    view.dom.dataset.splitAlignment = scope
    sheet = view.dom.ownerDocument.createElement('style')
    sheet.textContent = `[data-split-alignment="${scope}"] .page-split-cell {}`
    const root = view.root
    const host = 'head' in root ? root.head : root
    host.appendChild(sheet)
    alignmentSheets.set(view, sheet)
  }
  return (sheet.sheet!.cssRules[0] as CSSStyleRule).style
}

export function clearSplitRowAlignment(view: EditorView): void {
  const sheet = alignmentSheets.get(view)
  if (!sheet) return
  sheet.remove()
  alignmentSheets.delete(view)
  delete view.dom.dataset.splitAlignment
}

/** Row fills and column widths are committed together. A centered spanning
 * cell can settle at a different offset after that commit. Pin its source
 * content to the measured line coordinates of the finished page boundary. */
export function alignSplitRowContent(view: EditorView, bands: SplitRowBand[], zoom: number) {
  if (!bands.some((band) => band.anchors?.length)) {
    clearSplitRowAlignment(view)
    return
  }
  const style = cellAlignmentStyle(view)
  const offsets = bands.flatMap((band) => {
    const rowTop = band.row.getBoundingClientRect().top
    return (band.anchors ?? []).flatMap(({ pos, top }) => {
      const el = view.nodeDOM(pos)
      if (!(el instanceof HTMLElement)) return []
      const name = '--page-split-anchor-' + pos
      const previous = parseFloat(style.getPropertyValue(name)) || 0
      const move = parseFloat(el.style.getPropertyValue('--page-split-move')) || 0
      const actual = (el.getBoundingClientRect().top - rowTop) / zoom
      return [{ name, px: Math.round((band.rowOffset + top - actual + previous + move) * 64) / 64 }]
    })
  })
  for (const { name, px } of offsets) {
    const value = px + 'px'
    if (style.getPropertyValue(name) !== value) style.setProperty(name, value)
  }
  // A document edit can move every cell position below it. Once a full pass
  // has rebuilt the decorations, those old positions no longer have readers.
  const current = new Set(offsets.map(({ name }) => name))
  for (const name of Array.from(style)) if (!current.has(name)) style.removeProperty(name)
}
