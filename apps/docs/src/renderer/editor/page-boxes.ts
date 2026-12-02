/**
 * The sheets the canvas shows after a pagination pass, for whatever is laid
 * per page beside the document: one box per sheet with its text area. The
 * pass hands over a reader, and the geometry is only worked out when someone
 * listens or asks.
 */
import type { SectionSettings } from '@genoffice/docx-engine'
import { pageMargins } from '../page-margins'
import { pagePaperEdges, type PageCut } from '../pagination-cuts'
import { effectiveBottomPx } from '../pagination-sections'

const twipsToPx = (twips: number) => (twips / 1440) * 96

export interface PageBox {
  /** index into the pass's pages; the first of them where a turn drawn without a band joins two */
  page: number
  section: number
  /** the sheet, in px at zoom 1 from the page wrap's corner */
  left: number
  top: number
  width: number
  height: number
  /** from the sheet's edges to the text area, after the header and footer push */
  margin: { left: number; top: number; right: number; bottom: number }
}

export interface PageBoxInput {
  /** the editor box on the page wrap */
  origin: { x: number; y: number }
  /** the wrap's height: where a last sheet that joins several pages ends */
  height: number
  /** the first page: the editor box's own padding, which counts from its sheet, and that sheet on the shared paper */
  first: { marginTop: number; marginLeft: number; left: number; width: number }
  settingsOf: (section: number) => SectionSettings | undefined
  mirrorMargins?: boolean
}

/** One box per sheet, from the same paper edges the page borders and sheets are placed by. */
export function pageBoxesOf(cuts: readonly PageCut[], input: PageBoxInput): PageBox[] {
  if (cuts.length === 0) return []
  const { origin, first } = input
  const boxes: PageBox[] = []
  let sheet = { left: first.left, width: first.width }
  let open = {
    page: 0,
    top: origin.y,
    marginTop: first.marginTop,
    bodyLeft: first.left + first.marginLeft,
  }
  const close = (bottom: number) => {
    const cut = cuts[open.page]
    const set = input.settingsOf(cut.section)
    const left = open.bodyLeft - sheet.left
    boxes.push({
      page: open.page,
      section: cut.section,
      left: origin.x + sheet.left,
      top: open.top,
      width: sheet.width,
      height: bottom - open.top,
      margin: {
        left,
        top: open.marginTop,
        right: set
          ? twipsToPx(pageMargins(set, cut.pageNo, input.mirrorMargins === true).right)
          : left,
        bottom: set ? effectiveBottomPx(set, cut.hf.footerPx) : 0,
      },
    })
  }
  for (const edge of pagePaperEdges(cuts, first.marginTop)) {
    // a turn without a band of its own has no Y where one sheet ends and the next starts
    if (edge.gap.kind === 'cut' || edge.gap.floatGap) continue
    close(origin.y + edge.prevBottom)
    sheet = edge.gap.pageBox ?? sheet
    open = {
      page: edge.page,
      top: origin.y + edge.top,
      marginTop: edge.gap.marginTopPx,
      bodyLeft: edge.gap.marginLeftPx,
    }
  }
  // a last sheet of one page is as tall as its paper, whatever follows it on the canvas
  const lastSet = open.page === cuts.length - 1 && input.settingsOf(cuts[open.page].section)
  close(lastSet ? open.top + twipsToPx(lastSet.pageHeight) : input.height)
  return boxes
}

/** the sheet holding `y` (px from the wrap's top); the band below a sheet goes with it */
export function pageBoxAt(boxes: readonly PageBox[], y: number): PageBox | undefined {
  let found = boxes[0]
  for (const box of boxes) {
    if (box.top > y) break
    found = box
  }
  return found
}

export interface PageBoxes {
  wrap: HTMLElement
  boxes: readonly PageBox[]
}

/** The boxes of the pass that laid `pm` out, read off the canvas as it stands. */
export function measurePageBoxes(
  pm: HTMLElement,
  cuts: readonly PageCut[],
  input: Pick<PageBoxInput, 'settingsOf' | 'mirrorMargins'> & {
    first: { left: number; width: number }
  },
): PageBoxes | null {
  const wrap = pm.closest<HTMLElement>('.page-wrap')
  if (!wrap || !pm.isConnected) return null
  const zoomEl = wrap.closest('.doc-zoom')
  const zoom = zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
  const wr = wrap.getBoundingClientRect()
  const pr = pm.getBoundingClientRect()
  const style = getComputedStyle(pm)
  return {
    wrap,
    boxes: pageBoxesOf(cuts, {
      ...input,
      origin: { x: (pr.left - wr.left) / zoom, y: (pr.top - wr.top) / zoom },
      height: wr.height / zoom,
      first: {
        ...input.first,
        marginTop: parseFloat(style.paddingTop) || 0,
        marginLeft: parseFloat(style.paddingLeft) || 0,
      },
    }),
  }
}

type Reader = () => PageBoxes | null
type Listener = (pass: PageBoxes | null) => void

let reader: Reader | null = null
let latest: PageBoxes | null | undefined
const listeners = new Set<Listener>()

/** the boxes of the last pass, worked out on first use and kept until the next pass */
export function latestPageBoxes(): PageBoxes | null {
  if (latest === undefined) latest = reader?.() ?? null
  return latest
}

/**
 * A pagination pass has finished. `read` gives its boxes and runs at most
 * once, and not at all while nobody listens or asks; null when the canvas
 * shows no sheets.
 */
export function publishPageBoxes(read: Reader | null): void {
  reader = read
  latest = undefined
  if (listeners.size === 0) return
  const pass = latestPageBoxes()
  for (const listener of [...listeners]) listener(pass)
}

/** Called with the boxes as they stand and again after every pass, until the returned function is called. */
export function onPageBoxes(listener: Listener): () => void {
  listeners.add(listener)
  listener(latestPageBoxes())
  return () => {
    listeners.delete(listener)
  }
}
