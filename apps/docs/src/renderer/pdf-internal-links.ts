/**
 * Measures in-document links (bookmark hyperlinks, TOC entries) on the
 * paginated preview so the PDF export can stamp GoTo annotations: Chromium
 * drops fragment links whose target has no `id` in the print job, and the
 * chunked export never has the target page in the same job anyway.
 *
 * Every body window (`.pv-content[data-pv-body]`: a page's slice or one
 * column of it) is a clone of the document flow pulled up inside a `.pv-clip`
 * box, so an element's flow position is its offset from the clone's top and
 * the window starts where the clip's top edge cuts the clone. Forced breaks
 * take no room in that flow: the window an element belongs to is the last
 * one whose start lies at or before its flow position, not the clone whose
 * box happens to contain it.
 */
import type { Block } from '@genoffice/docx-engine'
import type { PdfInternalLink } from '../shared/ipc'
import { pageOfY } from './pagination-slices'

interface PageBox {
  index: number
  left: number
  top: number
  width: number
  height: number
}

interface FlowWindow {
  page: PageBox
  start: number
  /** viewport y of the declared cut, including lifted or margin-opened clips */
  cutTop: number
  /** rendered px per flow px (print-markup scale) */
  k: number
}

const norm = (s: string) => s.replace(/\s+/g, '')

function* flowWindows(pvPages: HTMLElement[]) {
  for (const pageEl of pvPages) {
    const r = pageEl.getBoundingClientRect()
    if (r.width <= 0 || r.height <= 0) continue
    const page: PageBox = {
      index: Number(pageEl.dataset.pvPage),
      left: r.left,
      top: r.top,
      width: r.width,
      height: r.height,
    }
    for (const el of pageEl.querySelectorAll<HTMLElement>('.pv-content[data-pv-body]')) {
      const clip = el.closest<HTMLElement>('.pv-clip')
      if (!clip) continue
      const cr = el.getBoundingClientRect()
      const k = el.offsetWidth > 0 && cr.width > 0 ? cr.width / el.offsetWidth : 1
      const clipTop = clip.getBoundingClientRect().top
      // The slicer already records this cut in document coordinates. Inferring
      // it from offsetWidth (integer pixels) compounds rounding across pages.
      const start =
        el.dataset.pvWin === undefined ? (clipTop - cr.top) / k : Number(el.dataset.pvWin)
      const cutTop = clipTop + Number(el.dataset.pvCutInset ?? 0) * k
      yield { el, page, start, cutTop, k }
    }
  }
}

/** the last window whose slice starts at or before the flow position */
function windowAt(windows: FlowWindow[], flowY: number): FlowWindow {
  let hit = windows[0]
  for (const w of windows) {
    if (flowY >= w.start - 1) hit = w
    else break
  }
  return hit
}

type BookmarkBlock = Pick<Block, 'docxIndex' | 'bookmarks' | 'hiddenBookmarks'>
type Target = { win: FlowWindow; flowY: number; inset: number }
type LinkRect = Pick<PdfInternalLink, 'page' | 'x' | 'y' | 'w' | 'h'>

const windowOrder = (a: FlowWindow, b: FlowWindow) =>
  a.start - b.start || a.page.index - b.page.index

/** Measure a print group while its sheets exist. Only numbers and bookmark names
 * survive the next mount, including targets whose source is in a later group. */
export function createPdfLinkCollector(blocks: BookmarkBlock[]) {
  const idxByAnchor = new Map<string, number>()
  for (const b of blocks) {
    if (b.docxIndex == null) continue
    for (const a of [...(b.hiddenBookmarks ?? []), ...(b.bookmarks ?? [])])
      if (!idxByAnchor.has(a)) idxByAnchor.set(a, b.docxIndex)
  }
  const bookmarkIdx = new Set(idxByAnchor.values())
  const byIdx = new Map<number, Target>()
  const byTitle = new Map<string, Target>()
  const windows: FlowWindow[] = []
  const sources: Array<{
    win: FlowWindow
    flowY: number
    idx?: number
    title: string
    rect: LinkRect
  }> = []

  function measureTarget<K>(targets: Map<K, Target>, key: K, el: HTMLElement, win: FlowWindow) {
    const prev = targets.get(key)
    if (prev && windowOrder(prev.win, win) <= 0) return
    const sourceY = el.dataset.pvTargetFlowY
    const flowY =
      sourceY === undefined
        ? win.start + (el.getBoundingClientRect().top - win.cutTop) / win.k
        : Number(sourceY)
    targets.set(key, { win, flowY, inset: Number(el.dataset.pvTargetInset ?? 0) })
  }

  function add(pages: HTMLElement[]) {
    for (const { el, ...win } of flowWindows(pages)) {
      windows.push(win)
      const { page } = win
      for (const target of el.querySelectorAll<HTMLElement>('[data-idx]')) {
        const idx = Number(target.dataset.idx)
        if (bookmarkIdx.has(idx)) measureTarget(byIdx, idx, target, win)
      }
      for (const target of el.querySelectorAll<HTMLElement>('h1,h2,h3,h4,h5,h6')) {
        measureTarget(byTitle, norm(target.textContent ?? ''), target, win)
      }
      for (const link of el.querySelectorAll<HTMLElement>('a[href^="#"], .doc-toc-line')) {
        const href = link.getAttribute('href')
        const idx = idxByAnchor.get(href ? href.slice(1) : (link.dataset.tocAnchor ?? ''))
        const title = href ? '' : norm(link.dataset.tocTitle ?? '')
        if (idx === undefined && !title) continue
        for (const r of link.getClientRects()) {
          const x1 = Math.max(0, r.left - page.left)
          const y1 = Math.max(0, r.top - page.top)
          const x2 = Math.min(page.width, r.right - page.left)
          const y2 = Math.min(page.height, r.bottom - page.top)
          if (x2 - x1 < 1 || y2 - y1 < 1) continue
          sources.push({
            win,
            idx,
            title,
            flowY: win.start + ((r.top + r.bottom) / 2 - win.cutTop) / win.k,
            rect: {
              page: page.index,
              x: x1 / page.width,
              y: y1 / page.height,
              w: (x2 - x1) / page.width,
              h: (y2 - y1) / page.height,
            },
          })
        }
      }
    }
  }

  function finish(): PdfInternalLink[] {
    windows.sort(windowOrder)
    sources.sort((a, b) => windowOrder(a.win, b.win))
    const out: PdfInternalLink[] = []
    for (const { win, flowY, idx, title, rect } of sources) {
      const target = idx !== undefined ? byIdx.get(idx) : byTitle.get(title)
      if (!target || windowAt(windows, flowY) !== win) continue
      const dest = windows[pageOfY(windows, target.flowY)]
      const y = dest.cutTop - dest.page.top + (target.flowY + target.inset - dest.start) * dest.k
      out.push({
        ...rect,
        toPage: dest.page.index,
        toY: Math.min(1, Math.max(0, y / dest.page.height)),
      })
    }
    return out
  }
  return { add, finish }
}

export function collectPdfInternalLinks(
  pvPages: HTMLElement[],
  blocks: BookmarkBlock[],
): PdfInternalLink[] {
  if (!pvPages.some((page) => page.querySelector('a[href^="#"], .doc-toc-line'))) return []
  const collector = createPdfLinkCollector(blocks)
  collector.add(pvPages)
  return collector.finish()
}

/** the edit canvas holds links the direct (preview-less) print would export dead */
export function hasInternalLinks(): boolean {
  return document.querySelector('.ProseMirror a[href^="#"], .ProseMirror .doc-toc-line') !== null
}
