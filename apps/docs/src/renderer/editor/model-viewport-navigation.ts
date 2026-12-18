import type { ModelFlowSource } from '../pagination-model'
import type { paginateModelDocument } from '../pagination-model-layout'
import { fragmentTargetOffset, outerTableRows, rowSplitRulePage } from '../pagination-lines'
import { effectiveBottomPx, effectiveTopPx } from '../pagination-sections'
import type { ModelViewportPage } from './model-viewport-layout'

type Layout = Awaited<ReturnType<typeof paginateModelDocument>>

/** Locate one source caret against retained page geometry. Only its source
 * block and neighbors are mounted, including when a block spans many pages. */
export async function locateModelViewportTarget(
  source: ModelFlowSource,
  layout: Layout,
  pages: ModelViewportPage[],
  position: number,
  preferred: number | undefined,
) {
  const doc = layout.document
  if (source.doc !== doc || position < 0 || position > doc.content.size) return
  const resolved = doc.resolve(position)
  const index = Math.min(doc.childCount - 1, resolved.index(0))
  if (index < 0) return
  const pos =
    position === doc.content.size
      ? position - doc.lastChild!.nodeSize
      : resolved.posAtIndex(index, 0)
  const blockIndex = layout.blocks.findIndex((b) => b.sourcePos === pos)
  if (blockIndex < 0) return
  const block = layout.blocks[blockIndex]
  try {
    const window = source.window.render(Math.max(0, index - 1), Math.min(doc.childCount, index + 2))
    await source.prepare(window, layout.rowFills)
    source.signal.throwIfAborted()
    const { view, sourceFrom } = window
    const el = view.nodeDOM(pos - sourceFrom)
    if (!(el instanceof HTMLElement)) return
    const local = position - sourceFrom
    const at = view.nodeDOM(local)
    const dom = view.domAtPos(local, 1)
    const target =
      at instanceof HTMLElement
        ? at
        : dom.node.nodeType === 3
          ? dom.node.parentElement
          : (dom.node as Element)
    const coords =
      at instanceof HTMLElement ? at.getBoundingClientRect() : view.coordsAtPos(local, 1)
    // At a node boundary reveal its leading edge, including tall rows and pictures.
    const y =
      coords.top +
      (at instanceof HTMLElement
        ? Math.min(0.5, (coords.bottom - coords.top) / 2)
        : (coords.bottom - coords.top) / 2)
    const virtual = block.top + (block.leadFoldPx ?? 0) + y - el.getBoundingClientRect().top
    const cell = target?.closest('td,th')
    const row = cell?.parentElement
    const rows = el instanceof HTMLTableElement ? outerTableRows(el) : []
    const rowNumber = row ? rows.indexOf(row) : -1
    const child =
      cell && target ? Array.from(cell.children).find((c) => c.contains(target)) : undefined
    const childBounds = child?.getBoundingClientRect()
    const splits =
      rowNumber < 0
        ? []
        : (layout.out.rowSplits ?? []).filter(
            (split) => split.row === rowNumber && Math.abs(split.blockTop - block.top) < 0.5,
          )
    const candidates = pages.map((_, i) => i)
    if (preferred !== undefined && candidates[preferred] !== undefined) {
      candidates.splice(preferred, 1)
      candidates.unshift(preferred)
    }
    for (const i of candidates) {
      const page = pages[i]
      const cut = layout.cuts[page.cutIndex]
      const next = layout.cuts[page.cutIndex + 1]
      if (
        cut.blank ||
        cut.lead.kind === 'tail' ||
        cut.lead.block > blockIndex ||
        (next &&
          next.lead.kind !== 'tail' &&
          (next.lead.block < blockIndex ||
            (next.lead.block === blockIndex && next.lead.kind === 'block')))
      )
        continue
      const rules = splits.flatMap((split) =>
        split.rules.filter((r) => rowSplitRulePage(layout.slices, r.from) === page.cutIndex),
      )
      const shift =
        cell && row && child && childBounds && rules.length
          ? fragmentTargetOffset(
              rules,
              Array.from(row.children).indexOf(cell),
              Array.from(cell.children).indexOf(child),
              y - childBounds.top,
              childBounds.height,
            )
          : 0
      if (shift === undefined) continue
      const flowY = virtual + shift
      if (flowY < cut.start || flowY >= cut.end) continue
      const top = effectiveTopPx(page.section, cut.hf.headerPx)
      const spare = Math.max(
        0,
        page.height -
          top -
          effectiveBottomPx(page.section, cut.hf.footerPx) -
          (cut.end - cut.start),
      )
      const offset =
        page.section.vAlign === 'center' ? spare / 2 : page.section.vAlign === 'bottom' ? spare : 0
      return {
        index: i,
        y: page.top + top + offset + (cut.repeatHeader?.height ?? 0) + flowY - cut.start,
      }
    }
  } finally {
    source.window.destroy()
  }
}
