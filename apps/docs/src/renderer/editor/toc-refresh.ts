import type { Node as PmNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import type { Block, FieldDisplay } from '@genoffice/docx-engine'
import type { EditorView } from '@tiptap/pm/view'

import { measureTocLeader } from './decoration-extensions'
import { pageOfY } from '../pagination-slices'
import { collectHeadings, type HeadingRef, type HeadingStyles } from './headings'

/**
 * Backfill tocLine fieldDisplay pages from freshly measured heading pages.
 *
 * `displays` is aligned with `headings` (document order): one formatted page
 * string per heading, or undefined when the heading was not measured
 * (unmeasured entries keep their tocLine untouched instead of shifting later
 * pages up). The caller formats via the owning section's pgNumType, so
 * Roman/letter/dashed numbers survive the refresh. Duplicate titles keep
 * their own entries — the Nth tocLine with a title takes the Nth same-titled
 * heading's page (extras reuse the last one, matching a stale TOC with more
 * lines than headings).
 *
 * Returns true when `tr` gained at least one node update.
 */
export function applyTocPageDisplays(
  doc: PmNode,
  tr: Transaction,
  headings: HeadingRef[],
  displays: Array<string | undefined>,
  pageOfBookmark?: (name: string) => string | undefined,
): boolean {
  return visitTocPageDisplays(
    doc,
    headings,
    displays,
    (pos, right) => {
      const field = doc.nodeAt(pos)!.attrs.fieldDisplay as FieldDisplay
      if (field.right === right) return false
      // A page number can change whether the TOC tail needs its own line.
      // Retain the space for labels already seen so a shorter result cannot
      // undo the pagination that produced it. Only right is written to DOCX.
      const layoutPageLabels = previousPageLabels(field.layoutPageLabels, field.right, right)
      tr.setNodeAttribute(pos, 'fieldDisplay', { ...field, right, layoutPageLabels })
      return true
    },
    pageOfBookmark,
  )
}

function visitTocPageDisplays(
  doc: PmNode,
  headings: HeadingRef[],
  displays: Array<string | undefined>,
  update: (pos: number, right: string) => boolean,
  pageOfBookmark?: (name: string) => string | undefined,
): boolean {
  const pagesOfTitle = new Map<string, Array<string | undefined>>()
  headings.forEach((h, i) => {
    const key = h.text.trim()
    const list = pagesOfTitle.get(key)
    if (list) list.push(displays[i])
    else pagesOfTitle.set(key, [displays[i]])
  })
  if (pagesOfTitle.size === 0) return false
  let changed = false
  const seen = new Map<string, number>()
  doc.forEach((node, offset) => {
    if (node.type.name !== 'docProtected') return
    const field = node.attrs.fieldDisplay as {
      kind?: string
      left?: string
      right?: string
      anchor?: string
      pageRef?: string
    } | null
    if (field?.kind !== 'tocLine') return
    const key = (field.left ?? '').trim()
    const list = pagesOfTitle.get(key)
    // Only fields matched to authored headings participate in automatic save
    // refresh. Other cached field results belong to the imported document.
    if (!list) return
    const nth = seen.get(key) ?? 0
    seen.set(key, nth + 1)
    const anchor = field.pageRef ?? field.anchor
    const bookmarked = list.length > 1 && anchor ? pageOfBookmark?.(anchor) : undefined
    const right = bookmarked ?? list[Math.min(nth, list.length - 1)]
    if (right !== undefined && update(offset, right)) changed = true
  })
  return changed
}

type TocBlock = Pick<Block, 'docxIndex' | 'bookmarks' | 'hiddenBookmarks'>
export interface TocGeometry {
  blocks: ReadonlyArray<{ top: number; docxIndex?: number; sourcePos?: number }>
  cuts: ReadonlyArray<{ start: number; display: string }>
}

function writePage(page: Element, right: string): boolean {
  if (page.textContent === right) return false
  const previous = page.textContent
  const tail = page.closest('.doc-toc-tail')
  let slot = tail?.querySelector(':scope > .doc-toc-page-slot')
  if (!slot && previous && tail) {
    slot = page.cloneNode(false) as Element
    slot.classList.replace('doc-toc-page', 'doc-toc-page-slot')
    slot.setAttribute('aria-hidden', 'true')
    tail.append(slot)
  }
  if (slot) {
    const labels = new Set(
      Array.from(
        slot.querySelectorAll<HTMLElement>('[data-toc-label]'),
        (sample) => sample.dataset.tocLabel,
      ),
    )
    for (const value of [previous, right]) {
      if (!value || labels.has(value)) continue
      const sample = page.ownerDocument.createElement('span')
      sample.dataset.tocLabel = value
      slot.append(sample)
      labels.add(value)
    }
  }
  page.textContent = right
  return true
}

function previousPageLabels(
  labels: string[] | undefined,
  previous: string | undefined,
  right: string,
) {
  const reserve = new Set(labels)
  if (previous) reserve.add(previous)
  reserve.delete(right)
  return [...reserve]
}

export function tocBookmarkPages(source: readonly TocBlock[], { blocks, cuts }: TocGeometry) {
  // Most documents have no linked TOC. Build the index only when a line uses it.
  let pages: Map<string, string> | undefined
  return (name: string) => {
    if (!cuts.length) return undefined
    if (!pages) {
      pages = new Map()
      const tops = new Map(blocks.map((b) => [b.docxIndex, b.top]))
      for (const b of source) {
        if (b.docxIndex == null || (!b.bookmarks?.length && !b.hiddenBookmarks?.length)) continue
        const top = tops.get(b.docxIndex)
        if (top === undefined) continue
        const page = cuts[pageOfY(cuts, top)].display
        for (const anchor of b.bookmarks ?? []) pages.set(anchor, page)
        for (const anchor of b.hiddenBookmarks ?? []) pages.set(anchor, page)
      }
    }
    return pages.get(name)
  }
}

export function backfillTocAnchors(
  lines: Iterable<HTMLElement>,
  source: readonly TocBlock[],
  geometry: TocGeometry,
  dirty: boolean,
  assign = writePage,
) {
  backfillTocPageDom(lines, tocBookmarkPages(source, geometry), dirty, assign)
}

/** Pages of the measured headings in document order, including section numbering. */
export function measuredHeadingPages(doc: PmNode, geometry: TocGeometry, styles?: HeadingStyles) {
  const headings = collectHeadings(doc, styles)
  const tops = new Map(geometry.blocks.map((b) => [b.sourcePos, b.top]))
  const displays = headings.map(({ pos }) => {
    const top = tops.get(pos)
    return top === undefined ? undefined : geometry.cuts[pageOfY(geometry.cuts, top)]?.display
  })
  return { headings, displays }
}

/** Populate field results on the frozen output view without changing the editable document. */
export function refreshOutputToc(
  view: EditorView,
  geometry: TocGeometry,
  source: readonly TocBlock[],
  styles: HeadingStyles | undefined,
  dirty: boolean,
  checkReflow = false,
) {
  const changes = new Map<Element, string>()
  const assign = (page: Element, right: string) => {
    // A bookmark takes precedence over a title, including when the cached
    // number is already correct at the bookmark.
    if (page.textContent === right) return changes.delete(page)
    changes.set(page, right)
    return true
  }
  if (dirty) {
    const { headings, displays } = measuredHeadingPages(view.state.doc, geometry, styles)
    visitTocPageDisplays(view.state.doc, headings, displays, (pos, right) => {
      const node = view.nodeDOM(pos)
      const page = node instanceof Element && node.querySelector('.doc-toc-page')
      return !!page && assign(page, right)
    })
  }
  backfillTocAnchors(
    view.dom.querySelectorAll('.doc-toc-line[data-toc-anchor]'),
    source,
    geometry,
    dirty,
    assign,
  )
  const updated = []
  if (checkReflow) {
    for (const page of changes.keys()) {
      const line = page.closest<HTMLElement>('.doc-toc-line')
      if (line) updated.push({ line, height: line.getBoundingClientRect().height })
    }
  }
  for (const [page, right] of changes) writePage(page, right)
  // Resolve all tab widths before writing any. A wider page number can push
  // the tail onto another line, moving headings after the TOC to another page.
  const placements = updated.map(({ line }) => measureTocLeader(line))
  for (const placement of placements) {
    if (placement) placement.tail.style.setProperty('--doc-toc-gap', placement.gap)
  }
  return updated.some(({ line, height }) => line.getBoundingClientRect().height !== height)
}

/**
 * DOM-only TOC page refresh from the live layout. Until the document is edited
 * (`dirty`) a stored field result stays, as in Word; empty ones take the live page.
 */
export function backfillTocPageDom(
  tocLines: Iterable<HTMLElement>,
  pageTextOf: (anchor: string) => string | undefined,
  dirty: boolean,
  assign = writePage,
): number {
  let n = 0
  for (const el of tocLines) {
    const pageEl = el.querySelector('.doc-toc-page')
    if (!pageEl) continue
    const live = el.hasAttribute('data-toc-live')
    if (!dirty && !live && (pageEl.textContent ?? '').trim() !== '') continue
    const text = pageTextOf(el.getAttribute('data-toc-anchor') ?? '')
    if (text === undefined) continue
    // a page we filled ourselves keeps following the layout on later passes
    if (!dirty && !live) el.setAttribute('data-toc-live', '')
    if (assign(pageEl, text)) n++
  }
  return n
}
