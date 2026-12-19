import type { SectionSettings } from '@genoffice/docx-engine'
import type { Fragment } from '@tiptap/pm/model'
import { pageMargins } from '../page-margins'
import type { PageCut, PageLead } from '../pagination-cuts'
import { outerTableRows, rowSplitRulePage, rowSplitRuleStyle } from '../pagination-lines'
import { anchorShiftPx } from '../pagination-measure'
import type { ModelFlowSource, PreparedModelWindow } from '../pagination-model'
import type { ModelPageSettings, paginateModelDocument } from '../pagination-model-layout'
import type { BlockBox } from '../pagination-types'
import { isSkippedProtected } from '../pagination-plan'
import {
  effectiveBottomPx,
  effectiveTopPx,
  pageLeftPx,
  paperWidthPx,
  sectionPageBox,
  sectionVertical,
} from '../pagination-sections'
import {
  bodyWindowHeight,
  pinnedFloatPage,
  seamDecision,
  seamWindow,
  sliceStartsVisiblePage,
  tableRowTops,
} from '../pagination-slices'
import type { MountedModelWindow } from './model-measure-window'
import { locatePageLead, modelTableRowPosition } from './page-lead-anchor'
import {
  mappedRow,
  naturalLeftOf,
  paintSpans,
  tocLeadersOf,
  type CellChildren,
  type ModelBlockPaint,
  type SourceRange,
  type Span,
} from './model-paint-facts'
import { GAP_BAND } from './pagination-gaps'
import { hasLineNumbering, lineNumberDistancePx, numberLines } from './line-numbers'
import type { TableHeaderGeometry } from './viewport-table-header'
import type { ViewportTableCorner } from './viewport-layout'

type Publication = Awaited<ReturnType<typeof paginateModelDocument>>
interface Box {
  left: number
  top: number
  width: number
  height: number
}

/** A front/behind picture whose anchor paragraph occupies its own page paints
 * on that sheet even when its rectangle extends past the short body window. */
function isStandalonePicture(
  layout: Publication,
  pageIndex: number,
  f: Publication['floats'][number],
) {
  if (f.pinned || f.pageRelV) return false
  const cut = layout.cuts[pageIndex]
  const next = layout.cuts[pageIndex + 1]
  const block = layout.blocks[cut.lead.block]
  if (
    cut.lead.kind !== 'block' ||
    block?.sourcePos !== f.sourcePos ||
    cut.regions ||
    cut.repeatHeader
  )
    return false
  if (
    next
      ? next.lead.kind !== 'block' || next.lead.block !== cut.lead.block + 1
      : cut.lead.block + 1 !== layout.blocks.length
  )
    return false
  const node = layout.document.nodeAt(f.sourcePos)
  return (
    node?.type.name === 'docProtected' &&
    node.attrs.blockType === 'image' &&
    (node.attrs.imageWrap === 'front' || node.attrs.imageWrap === 'behind')
  )
}

export interface ModelViewportPage extends Box {
  cutIndex: number
  section: SectionSettings
}

/** Frames are in unscaled Docs canvas pixels, with paper centered on the widest section. */
export function modelViewportPages(
  layout: Publication,
  settings: ModelPageSettings,
  fallback: SectionSettings,
): ModelViewportPage[] {
  const width = paperWidthPx(settings.sections, fallback)
  const pages: ModelViewportPage[] = []
  let top = 0
  layout.cuts.forEach((cut, cutIndex) => {
    if (!sliceStartsVisiblePage(cut, layout.cuts[cutIndex - 1])) return
    const section = settings.sections[cut.section]?.settings ?? fallback
    const box = sectionPageBox(section)
    pages.push({
      cutIndex,
      section,
      left: pageLeftPx(section, width),
      top,
      width: box.width,
      height: box.height,
    })
    top += box.height + GAP_BAND
  })
  return pages
}

function paperBody(page: ModelViewportPage, cut: PageCut) {
  const marginTop = effectiveTopPx(page.section, cut.hf.headerPx)
  const height = page.height - marginTop - effectiveBottomPx(page.section, cut.hf.footerPx)
  const spare = Math.max(0, height - (cut.end - cut.start))
  const offset =
    page.section.vAlign === 'center' ? spare / 2 : page.section.vAlign === 'bottom' ? spare : 0
  return { marginTop, height, top: page.top + marginTop + offset, offset }
}

export function modelViewportLineNumbers(
  layout: Publication,
  pages: readonly ModelViewportPage[],
  settings: ModelPageSettings,
  mirrorMargins: boolean,
) {
  if (!hasLineNumbering(settings.sections)) return
  const lines = pages.flatMap((page, index) => {
    const cut = layout.cuts[page.cutIndex]
    if (cut.blank || cut.lead.block < 0 || cut.regions) return []
    const next = layout.cuts[page.cutIndex + 1]
    const end = next && next.lead.block >= 0 ? next.lead.block + 1 : layout.blocks.length
    const top = paperBody(page, cut).top - page.top + (cut.repeatHeader?.height ?? 0)
    const left = pageMargins(page.section, cut.pageNo, mirrorMargins).left / 15
    return layout.blocks.slice(cut.lead.block, end).flatMap((block) => {
      const section = block.section ?? cut.section
      const numbering = settings.sections[section]?.settings.lineNumbers
      if (!numbering || !block.numberedLines) return []
      const origin = block.top + (block.leadFoldPx ?? 0)
      return block.numberedLines.flatMap(([start, end]) => {
        const mid = origin + (start + end) / 2
        if (mid < cut.start || mid >= cut.end) return []
        return [
          {
            page: index,
            col: 0,
            section,
            top: top + origin + start - cut.start,
            height: end - start,
            right: left - lineNumberDistancePx(numbering),
          },
        ]
      })
    })
  })
  const marks: Array<Array<{ top: number; height: number; right: number; label: string }>> =
    pages.map(() => [])
  for (const { line, label } of numberLines(
    lines,
    (section) => settings.sections[section]?.settings.lineNumbers,
  ))
    marks[line.page].push({ top: line.top, height: line.height, right: line.right, label })
  return marks
}

interface Placement {
  from: number
  to: number
  box: Box
  tableRows?: SourceRange
  tableCorner?: ViewportTableCorner
  topShift?: number
  hidden?: boolean
  tocLeaders?: (number | null)[]
}

const tableRowGroups = new WeakMap<Fragment, Array<{ first: number; end: number }>>()

function rowGroups(table: ModelFlowSource['doc']) {
  const existing = tableRowGroups.get(table.content)
  if (existing) return existing
  const groups: Array<{ first: number; end: number }> = []
  let first = 0
  while (first < table.childCount) {
    let end = first + 1
    for (let i = first; i < end; i++) {
      table.child(i).forEach((cell) => {
        const span = Number(cell.attrs.rowspan ?? 1)
        const through = span ? Math.min(i + span, table.childCount) : table.childCount
        end = Math.max(end, through)
      })
    }
    const group = { first, end }
    for (let i = first; i < end; i++) groups.push(group)
    first = end
  }
  tableRowGroups.set(table.content, groups)
  return groups
}

function cropTablePlacement(
  block: Placement,
  table: ModelFlowSource['doc'],
  paint: NonNullable<ModelBlockPaint['table']>,
  clip: Box,
) {
  const rows = paint.rowBounds ?? []
  if (rows.length !== table.childCount || !rows.length) return
  const clipTop = clip.top - block.box.top - (block.topShift ?? 0)
  const clipBottom = clipTop + clip.height
  function firstMatching(matches: (row: (typeof rows)[number]) => boolean) {
    let first = 0
    let end = rows.length
    while (first < end) {
      const mid = (first + end) >>> 1
      if (matches(rows[mid])) end = mid
      else first = mid + 1
    }
    return first
  }
  const firstVisible = firstMatching(({ bottom }) => bottom > clipTop)
  if (firstVisible === rows.length || rows[firstVisible].top >= clipBottom) return
  const outside = firstMatching(({ top }) => top >= clipBottom)
  // Keep the neighboring rows for collapsed borders and every authored row
  // involved in a span that crosses the visible band.
  const groups = rowGroups(table)
  const first = groups[Math.max(0, firstVisible - 1)].first
  const end = groups[Math.min(outside, rows.length - 1)].end
  if (first === 0 && end === rows.length) return
  const from = paint.rowLeads[first]
  const to = end === rows.length ? block.to - 1 : paint.rowLeads[end]
  if (from === undefined || to === undefined || from >= to) return
  if (first > 0 && end === rows.length) {
    const measuredRows = rows.flatMap(({ top, bottom, extra, chrome }, i) => {
      const position = paint.rowLeads[i]
      const height = bottom - top - extra
      return position !== undefined && height > 0 ? [{ position, height, chrome }] : []
    })
    if (measuredRows.length !== rows.length) return
    block.tableCorner = { height: block.box.height, rows: measuredRows }
  }
  block.tableRows = { from, to }
  block.box = {
    ...block.box,
    top: block.box.top + rows[first].top - rows[0].top,
    height: rows[end - 1].bottom - rows[first].top,
  }
  if (first === 0 || !table.attrs.tblStyleId) return
  const leading = paint.header?.heights.length ?? 0
  const decorations: Span[] = []
  for (let index = first; index < end; index++) {
    const from = paint.rowLeads[index]
    if (from === undefined) continue
    const to = from + table.child(index).nodeSize
    decorations.push({
      from,
      to,
      through: to,
      inline: false,
      attrs: {
        'data-table-source-row': index % 2 === 0 ? 'even' : 'odd',
        ...(index < leading && { 'data-table-source-header': '1' }),
      },
    })
  }
  return decorations
}

function fragmentPaintSpans(block: Placement, spans: readonly Span[]) {
  const rows = block.tableRows
  if (!rows) return spans.map((span) => ({ ...span }))
  let first = 0
  let end = spans.length
  while (first < end) {
    const mid = (first + end) >>> 1
    if (spans[mid].from < rows.from) first = mid + 1
    else end = mid
  }
  const fragment: Span[] = []
  // A decoration on the table itself still applies to the fragment's table.
  for (let i = 0; i < spans.length && spans[i].from === block.from; i++) {
    const span = spans[i]
    if (!span.inline && span.to === block.to) fragment.push({ ...span })
  }
  for (let i = first; i < spans.length && spans[i].from < rows.to; i++)
    if (spans[i].to <= rows.to) fragment.push({ ...spans[i] })
  return fragment
}

export interface ModelViewportBody {
  clip: Box
  content: { canvas: Box; blocks: Placement[]; decorations: Span[] }
  /** A clipped presentation of the source header; this copy is not an editing target. */
  repeatedHeader?: {
    clip: Box
    content: ModelViewportBody['content']
    /** Page-specific body fragments do not change the source header's DOM. */
    copyFromBody?: true
    geometry?: TableHeaderGeometry
  }
}

/** Resolve the preview's per-page cell-child rules to exact PM nodes in
 * the owning native table. Anonymous DOM in a custom NodeView has no such
 * position; the caller must retain its existing presentation. */
function tableSpans(
  layout: Publication,
  page: number,
  block: BlockBox,
  getRow: (index: number) => CellChildren | undefined,
): Span[] | string {
  const styles = new Map<number, { to: number; css: string[] }>()
  const add = (child: SourceRange | undefined, style: string) => {
    if (!child) return false
    const existing = styles.get(child.from)
    if (existing) existing.css.push(style)
    else styles.set(child.from, { to: child.to, css: [style] })
    return true
  }
  for (const split of layout.out.rowSplits ?? []) {
    if (Math.abs(split.blockTop - block.top) >= 0.5) continue
    for (const rule of split.rules) {
      if (rowSplitRulePage(layout.slices, rule.from) !== page) continue
      const children = getRow(split.row)?.[rule.cell]
      // The preview hides all siblings after a clipped child. At the final
      // child that selector legitimately matches an empty range.
      if (children && rule.tail && rule.child === children.length) continue
      if (!children?.[rule.child]) return 'Split row has no matching cell child'
      for (let i = rule.child; i < (rule.tail ? children.length : rule.child + 1); i++)
        if (!add(children[i], rowSplitRuleStyle(rule)))
          return 'Cell fragment belongs to a DOM-only child'
    }
  }
  // Preview keeps the collapsed border at the next row seam while hiding
  // the new row's ink from the page above it.
  const cut = layout.cuts[page]
  if (
    layout.cuts[page + 1] &&
    cut.end > block.top + 0.5 &&
    cut.end < block.top + block.height - 0.5
  ) {
    const boundary = seamDecision(tableRowTops(block), cut.end)
    if (boundary && boundary.row > 0)
      for (const cell of getRow(boundary.row) ?? [])
        for (const child of cell)
          if (!add(child, 'visibility:hidden')) return 'Cell fragment belongs to a DOM-only child'
  }
  const spans: Span[] = []
  for (const [from, { to, css }] of styles)
    spans.push({ from, to, through: to, inline: false, attrs: { style: css.join(';') } })
  return spans
}

/** At most one prepared native window for successive cuts through a table.
 * Neither the document nor a different layout publication may share it. */
export interface ModelViewportReadCache {
  window?: {
    layout: Publication
    first: number
    end: number
    mounted: MountedModelWindow
  }
}

/** Read one clipped foreground body from the prepared source revision. Full
 * source paragraphs are laid out at their measured width; clipping a page
 * through a line leaves its marks, inline atoms and surrounding context intact. */
export function readModelViewportPage(
  source: ModelFlowSource,
  layout: Publication,
  page: ModelViewportPage,
  mirrorMargins: boolean,
  cache?: ModelViewportReadCache,
  useRetained = true,
): Promise<ModelViewportBody | { unavailable: string }> {
  const held = cache?.window
  const body = readViewportPageWindow(
    source,
    layout,
    page,
    mirrorMargins,
    cache,
    undefined,
    useRetained ? 'prefer-retained' : 'native',
  )
  if (!cache || held?.layout !== layout) return body
  return body.then((result) => {
    if (!('unavailable' in result)) return result
    // Neighbor-sensitive browser layout can make a wider retained window
    // unusable. Retry the original, exact range before marking a page so.
    cache.window = undefined
    source.window.destroy()
    return readViewportPageWindow(
      source,
      layout,
      page,
      mirrorMargins,
      cache,
      undefined,
      useRetained ? 'prefer-retained' : 'native',
    )
  })
}

/** Project a closed page while the solver still owns its natural measurement.
 * No read here may remount or destroy the borrowed view. */
export function readPreparedModelViewportPage(
  source: ModelFlowSource,
  layout: Publication,
  page: ModelViewportPage,
  mirrorMargins: boolean,
  prepared: PreparedModelWindow,
) {
  return readViewportPageWindow(source, layout, page, mirrorMargins, undefined, prepared)
}

/** Package a page from already measured geometry without mounting another view. */
export function readRetainedModelViewportPage(
  source: ModelFlowSource,
  layout: Publication,
  page: ModelViewportPage,
  mirrorMargins: boolean,
) {
  return readViewportPageWindow(
    source,
    layout,
    page,
    mirrorMargins,
    undefined,
    undefined,
    'retained',
  )
}

async function readViewportPageWindow(
  source: ModelFlowSource,
  layout: Publication,
  page: ModelViewportPage,
  mirrorMargins: boolean,
  cache?: ModelViewportReadCache,
  prepared?: PreparedModelWindow,
  measurement: 'prefer-retained' | 'native' | 'retained' = 'prefer-retained',
): Promise<ModelViewportBody | { unavailable: string }> {
  source.signal.throwIfAborted()
  if (source.doc !== layout.document)
    return { unavailable: 'Layout belongs to another document revision' }
  const cut = layout.cuts[page.cutIndex]
  const next = layout.cuts[page.cutIndex + 1]
  if (!cut || cut.blank || cut.lead.kind === 'tail')
    return { unavailable: 'Page contains no editable body lead' }
  if (cut.regions || sectionVertical(page.section))
    return { unavailable: 'Page needs column-region or vertical placements' }
  if (cut.liftTop || cut.floats.length)
    return { unavailable: 'Page needs lifted or floating table paint' }
  const first = layout.blocks[cut.lead.block]
  const last = next && next.lead.kind !== 'tail' ? layout.blocks[next.lead.block] : undefined
  if (first?.sourcePos === undefined || (last && last.sourcePos === undefined))
    return { unavailable: 'Page begins or ends in a virtual note or float block' }

  const doc = source.doc
  const firstIndex = doc.resolve(first.sourcePos).index(0)
  const boundary = last ? doc.resolve(last.sourcePos!).index(0) : doc.childCount
  const endIndex = boundary + (last && next.lead.kind !== 'block' ? 1 : 0)
  if (endIndex <= firstIndex) return { unavailable: 'Page has no editable source range' }
  const byPos = new Map(
    layout.blocks
      .slice(cut.lead.block, last ? next.lead.block + 1 : layout.blocks.length)
      .map((b) => [b.sourcePos, b]),
  )
  if (byPos.has(undefined))
    return { unavailable: 'Page needs virtual note or floating spill content' }
  let standalone = false
  const anchoredDrawings = new Map<number, Publication['floats']>()
  const { marginTop: mTop, height: contentH, top: bodyY, offset } = paperBody(page, cut)
  for (const f of layout.floats) {
    const owner = pinnedFloatPage(layout.slices, f.anchorTop)
    if (isStandalonePicture(layout, owner, f)) {
      if (owner === page.cutIndex) {
        if (standalone) return { unavailable: 'Picture page owns multiple floating objects' }
        standalone = true
        anchoredDrawings.set(f.sourcePos, [f])
      }
    } else if (
      owner === page.cutIndex ||
      (!f.pinned && !f.pageRelV && f.top < cut.end && f.top + f.height > cut.start)
    ) {
      const node = doc.nodeAt(f.sourcePos)
      if (
        owner !== page.cutIndex ||
        f.pinned ||
        f.pageRelV ||
        cut.repeatHeader ||
        f.top < cut.start ||
        f.top + f.height > cut.start + contentH ||
        node?.type.name !== 'docProtected'
      )
        return { unavailable: 'Page needs positioned floating paint' }
      const anchors = anchoredDrawings.get(f.sourcePos)
      if (anchors) anchors.push(f)
      else anchoredDrawings.set(f.sourcePos, [f])
    }
  }
  const sides = pageMargins(page.section, cut.pageNo, mirrorMargins)
  const left = page.left + sides.left / 15
  const seam = seamWindow(cut, next)
  const headerHeight = cut.repeatHeader?.height ?? 0
  const bodyLift = cut.repeatHeader ? 0 : seam.lift
  const openTop = page.cutIndex === 0 ? mTop : 0
  const paper = { left: page.left, top: page.top, width: page.width, height: page.height }
  const clip = standalone
    ? paper
    : {
        left: page.left,
        width: page.width,
        top: bodyY + headerHeight - openTop - bodyLift,
        height:
          openTop +
          bodyLift +
          bodyWindowHeight(cut, contentH, {
            full: !next && offset <= 0.5,
            hasNotes: false,
            seamExtend: seam.extend,
          }),
      }
  function project(
    facts?: ReadonlyMap<number, ModelBlockPaint>,
    mounted?: MountedModelWindow,
  ): ModelViewportBody | { unavailable: string } {
    const sourceFrom = mounted?.sourceFrom ?? 0
    const view = mounted?.view
    const naturalLeft = mounted ? naturalLeftOf(mounted) : 0
    const hasLead = (lead: PageLead): boolean => {
      const pos = layout.blocks[lead.block]?.sourcePos
      if (pos === undefined) return false
      if (facts) {
        const block = facts.get(pos)
        if (!block) return false
        if (lead.kind === 'block') return true
        if (lead.kind === 'row') return block.table?.rowLeads[lead.row ?? -1] !== undefined
        if (lead.kind === 'cell') {
          const line = block.table?.lines.find(
            (line) => line.offset >= (lead.lineOffset ?? 0) - 1.5,
          )
          // A continued row can contain space below its last line. That paper
          // owns a fragment of the authored row even when there is no ink to anchor.
          return line?.mapped ?? block.table?.rowLeads[lead.row ?? -1] !== undefined
        }
        return false
      }
      const el = view!.nodeDOM(pos - sourceFrom)
      if (!(el instanceof HTMLElement)) return false
      const anchor = locatePageLead(view!, el, lead, 1, undefined, sourceFrom)
      return (
        anchor.pos !== undefined ||
        (lead.kind === 'cell' &&
          !anchor.anchor &&
          !!anchor.row &&
          modelTableRowPosition(view!, anchor.row, sourceFrom) !== undefined)
      )
    }
    if (!hasLead(cut.lead) || (next && next.lead.kind !== 'tail' && !hasLead(next.lead)))
      return { unavailable: 'Page cut has no mapped source anchor' }
    const blocks: Placement[] = []
    const bandDecorations: Span[] = []
    let paintLeft = clip.left
    let paintRight = clip.left + clip.width
    let from = first.sourcePos!
    for (let i = firstIndex; i < endIndex; i++) {
      const node = doc.child(i)
      const to = from + node.nodeSize
      const b = byPos.get(from)
      const measured = facts?.get(from)
      const el = view?.nodeDOM(from - sourceFrom)
      const rect =
        measured?.box ?? (el instanceof HTMLElement ? el.getBoundingClientRect() : undefined)
      if (!rect || (measured && measured.nodeSize !== node.nodeSize))
        return { unavailable: 'Missing measured source block' }
      const drawings = anchoredDrawings.get(from)
      if (!b && rect.height === 0 && el && (!el.firstChild || isSkippedProtected(node))) {
        blocks.push({ from, to, box: { left, top: bodyY, width: 0, height: 0 }, hidden: true })
        from = to
        continue
      }
      if (
        !b ||
        b.measureSpan ||
        b.floated ||
        b.floatTable ||
        (b.floatBottom !== undefined && !drawings) ||
        b.pageRelVyPx !== undefined ||
        b.footnoteExtraPx ||
        b.oversizeLineH ||
        b.isEndnotes ||
        b.isFloatSpill
      )
        return { unavailable: 'Page needs a joined, floating, note or clipped block presentation' }
      if (
        b.domHeight === undefined ||
        Math.abs(rect.height - b.domHeight) > 0.05 ||
        (b.widthPx ?? b.fixedWidthPx) === undefined ||
        Math.abs(rect.width - (b.widthPx ?? b.fixedWidthPx!)) > 0.05
      )
        return { unavailable: 'Mounted block dimensions differ from published pagination' }
      // A slice uses the flow box. Absolute paint restores the same display
      // offset that measurement removed, including Word's paragraph leading.
      const topShift = measured ? measured.topShift : anchorShiftPx(el as HTMLElement)
      const box = {
        left: left + (rect.left - naturalLeft),
        top: bodyY + headerHeight + b.top + (b.leadFoldPx ?? 0) - cut.start,
        width: rect.width,
        height: rect.height,
      }
      paintLeft = Math.min(paintLeft, box.left)
      paintRight = Math.max(paintRight, box.left + box.width)
      if (drawings) {
        if (!(el instanceof HTMLElement) || measured)
          return { unavailable: 'Drawing has no measured anchor' }
        const children = Array.from(
          el.querySelectorAll<HTMLElement>(
            standalone
              ? ':scope > .doc-img-wrap'
              : ':scope > .doc-textbox, :scope > .box-rotator > .doc-textbox, :scope > .doc-img-wrap',
          ),
        ).filter((drawing) => drawing.getBoundingClientRect().height > 0)
        if (children.length !== drawings.length)
          return { unavailable: 'Drawing differs from its measured anchor' }
        for (const [i, drawing] of drawings.entries()) {
          const child = children[i]
          const bounds = child.getBoundingClientRect()
          const anchorRect = rect as DOMRect
          const y = box.top + topShift + bounds.top - anchorRect.top
          const x = box.left + bounds.left - anchorRect.left
          if (
            Math.abs(bounds.height - drawing.height) > 0.05 ||
            y < clip.top ||
            (standalone
              ? !el.matches('.doc-img-float-line') ||
                getComputedStyle(child).position !== 'absolute' ||
                Math.abs(bounds.top - anchorRect.top - (drawing.top - drawing.anchorTop)) > 0.05
              : Math.abs(y - (bodyY + drawing.top - cut.start)) > 0.05 ||
                y + bounds.height > clip.top + clip.height ||
                x < clip.left ||
                x + bounds.width > clip.left + clip.width)
          )
            return { unavailable: 'Drawing requires a separate paper placement' }
        }
      }
      const leaders = measured ? measured.tocLeaders : tocLeadersOf(el as HTMLElement)
      // Protected drawing blocks are repainted from their authored node. Carry
      // the natural flow's wrap band adjustments into that new presentation.
      if (el instanceof HTMLElement && el.classList.contains('doc-protected-floating')) {
        const drop = el.querySelector<HTMLElement>(
          ':scope > .doc-anchor-strut, :scope > .doc-textbox-stray',
        )?.style.paddingTop
        const minHeight = el.dataset.bandAdj
        if (drop || minHeight !== undefined)
          bandDecorations.push({
            from,
            to,
            through: to,
            inline: false,
            attrs: {
              style: [
                drop && `--doc-anchor-band-drop:${drop}`,
                minHeight !== undefined && `min-height:${minHeight}px !important`,
              ]
                .filter(Boolean)
                .join(';'),
            },
          })
      }
      blocks.push({
        from,
        to,
        box,
        ...(topShift ? { topShift } : {}),
        ...(leaders ? { tocLeaders: leaders } : {}),
      })
      from = to
    }
    if (!blocks.length) return { unavailable: 'Page contains no editable source blocks' }
    const nativeDecorations = facts
      ? undefined
      : paintSpans(mounted!, blocks[0].from - sourceFrom, blocks.at(-1)!.to - sourceFrom)
    if (typeof nativeDecorations === 'string') return { unavailable: nativeDecorations }
    const splitDecorations: Span[] = []
    const canvas = paper
    let repeatedHeader: ModelViewportBody['repeatedHeader']
    let sourceHeaderEnd: number | undefined
    if (cut.repeatHeader) {
      const table = blocks.find((b) => b.from === first.sourcePos)
      if (
        !table ||
        first.sourceKind !== 'table' ||
        Math.abs(first.top - cut.repeatHeader.top) > 0.5
      )
        return { unavailable: 'Repeated header belongs to another table' }
      const tableNode = doc.nodeAt(table.from)
      if (tableNode) {
        let row = 0
        let end = table.from + 1
        while (row < tableNode.childCount && first.tableRows?.[row]?.isHeader)
          end += tableNode.child(row++).nodeSize
        if (row > 0) sourceHeaderEnd = end
      }
      const top = bodyY + first.top + (first.leadFoldPx ?? 0) - cut.repeatHeader.top
      const headerLift = Math.max(0, seam.lift)
      repeatedHeader = {
        clip: {
          left: Math.min(page.left, table.box.left),
          width:
            Math.max(page.left + page.width, table.box.left + table.box.width) -
            Math.min(page.left, table.box.left),
          top: bodyY - headerLift,
          height: headerHeight + headerLift,
        },
        content: {
          canvas,
          blocks: [{ ...table, box: { ...table.box, top } }],
          decorations:
            nativeDecorations?.filter((s) => s.from >= table.from && s.to <= table.to) ?? [],
        },
      }
    }
    for (const block of blocks) {
      const record = byPos.get(block.from)
      if (record?.sourceKind !== 'table') continue
      let rowAt: (row: number) => CellChildren | undefined
      if (facts) {
        const table = facts.get(block.from)?.table
        if (!table) return { unavailable: 'Missing measured native table' }
        rowAt = (i) => table.rows[i]
      } else {
        const table = view!.nodeDOM(block.from - sourceFrom)
        if (!(table instanceof HTMLTableElement))
          return { unavailable: 'Split table has no native table view' }
        const rows = outerTableRows(table)
        const mapped = new Map<number, CellChildren>()
        rowAt = (i) => {
          if (!rows[i]) return
          if (!mapped.has(i)) mapped.set(i, mappedRow(mounted!, rows[i]))
          return mapped.get(i)
        }
      }
      const cellSpans = tableSpans(layout, page.cutIndex, record, rowAt)
      if (typeof cellSpans === 'string') return { unavailable: cellSpans }
      const headerEnd = sourceHeaderEnd
      if (
        repeatedHeader &&
        block.from === first.sourcePos &&
        headerEnd !== undefined &&
        !cellSpans.some(({ from }) => from < headerEnd)
      ) {
        repeatedHeader.copyFromBody = true
        const table = facts?.get(block.from)?.table
        const header = table?.header
        if (header) {
          const end = table.rowLeads[header.heights.length]
          if (end !== undefined && !cellSpans.some(({ from }) => from < end))
            repeatedHeader.geometry = header
        }
      }
      const table = doc.nodeAt(block.from)
      const tablePaint = facts?.get(block.from)?.table
      if (tablePaint?.rowBounds && table?.type.name === 'docTable') {
        const sourceRows = cropTablePlacement(block, table, tablePaint, clip)
        if (sourceRows) splitDecorations.push(...sourceRows)
        if (repeatedHeader && block.from === first.sourcePos) {
          if (block.tableRows && block.tableRows.from > block.from + 1) {
            delete repeatedHeader.copyFromBody
            delete repeatedHeader.geometry
          }
          cropTablePlacement(
            repeatedHeader.content.blocks[0],
            table,
            tablePaint,
            repeatedHeader.clip,
          )
        }
      }
      const rows = block.tableRows
      splitDecorations.push(
        ...(rows
          ? cellSpans.filter(({ from, to }) => from >= rows.from && to <= rows.to)
          : cellSpans),
      )
    }
    const decorations = facts
      ? blocks.flatMap((block) => fragmentPaintSpans(block, facts.get(block.from)!.spans))
      : nativeDecorations!
    if (facts && repeatedHeader) {
      const header = repeatedHeader.content.blocks[0]
      repeatedHeader.content.decorations = fragmentPaintSpans(header, facts.get(header.from)!.spans)
    }
    decorations.push(...bandDecorations, ...splitDecorations)
    decorations.sort((a, b) => a.from - b.from)
    for (let i = 1; i < decorations.length; i++)
      decorations[i].through = Math.max(decorations[i].to, decorations[i - 1].through)
    return {
      clip: { ...clip, left: paintLeft, width: paintRight - paintLeft },
      ...(repeatedHeader ? { repeatedHeader } : {}),
      content: {
        canvas,
        blocks,
        decorations,
      },
    }
  }
  if (measurement !== 'native' && layout.paint && !prepared && anchoredDrawings.size === 0) {
    const body = project(layout.paint)
    if (measurement === 'retained' || !('unavailable' in body)) return body
  }
  if (measurement === 'retained')
    return { unavailable: 'Page needs its measured presentation window' }

  let retain = false
  try {
    const mountFirst = Math.max(0, firstIndex - 1)
    const mountEnd = Math.min(doc.childCount, endIndex + 1)
    let measured = prepared
      ? {
          layout,
          ...prepared,
          end:
            prepared.first +
            (prepared.mounted.view.isDestroyed ? 0 : prepared.mounted.view.state.doc.childCount),
        }
      : cache?.window
    if (
      measured?.layout !== layout ||
      measured.first > mountFirst ||
      measured.end < mountEnd ||
      measured.mounted.view.isDestroyed
    ) {
      if (prepared) return { unavailable: 'Page needs a different measurement window' }
      const mounted = source.window.render(mountFirst, mountEnd)
      await source.prepare(mounted, layout.rowFills)
      measured = { layout, first: mountFirst, end: mountEnd, mounted }
    }
    source.signal.throwIfAborted()
    const body = project(undefined, measured.mounted)
    if (
      !('unavailable' in body) &&
      cache &&
      last?.sourceKind === 'table' &&
      next &&
      next.lead.kind !== 'block'
    ) {
      cache.window = measured
      retain = true
    }
    return body
  } finally {
    if (!retain && !prepared) {
      if (cache) cache.window = undefined
      source.window.destroy()
    }
  }
}
