import type { PDFDocumentProxy } from 'pdfjs-dist'
import { pdfToView } from '../annotations'
import type { PageGeom } from '../annotations'
import { drawPageOnce } from '../render-turns'
import type { PageEntry } from '../search'

/** A rectangle in PDF user space: [x1, y1, x2, y2], y up */
export type PdfRect = readonly [number, number, number, number]

/** A rectangle as displayed at scale 1: points from the page's top-left, y down */
export interface DisplayRect {
  x: number
  y: number
  width: number
  height: number
}

/**
 * A region the user dragged on a page for the AI (genspark-ai/genoffice#3161):
 * the text inside it, where it is, and a picture of it when it holds no text.
 */
export interface AiRegion {
  /** 0-based original page index */
  origIdx: number
  rect: PdfRect
  display: DisplayRect
  /** PNG (base64, no data: prefix) of the region; set only when it has no extractable text */
  image: string | null
  /** its text and picture are still being read: not the AI scope yet */
  reading?: boolean
}

/** Below this, a region has no text worth sending (same bar as a scanned page, isScannedText) */
const MIN_REGION_TEXT = 8

/** Page text covered by a rect (PDF user space), best-effort via the search index */
export function textUnderRect(entry: PageEntry, rect: PdfRect): string {
  const [x1, y1, x2, y2] = rect
  let out = ''
  for (const it of entry.items) {
    const yOverlap = Math.min(y2, it.y + it.h) - Math.max(y1, it.y)
    if (yOverlap < it.h * 0.5) continue
    const lo = Math.max(0, Math.min(1, (x1 - it.x) / (it.w || 1)))
    const hi = Math.max(0, Math.min(1, (x2 - it.x) / (it.w || 1)))
    if (hi <= lo) continue
    const len = it.end - it.start
    out += entry.text.slice(it.start + Math.round(len * lo), it.start + Math.round(len * hi))
  }
  return out.replace(/\s+/g, ' ').trim()
}

/** A region with too little text to send as text: a scanned area, a figure, a photo */
export const regionNeedsPicture = (text: string): boolean =>
  text.replace(/\s/g, '').length < MIN_REGION_TEXT

/** The rect as displayed (rotation applied), in points from the page's top-left at scale 1 */
export function regionDisplayRect(geom: PageGeom, rect: PdfRect): DisplayRect {
  const [ax, ay] = pdfToView(geom, rect[0], rect[1])
  const [bx, by] = pdfToView(geom, rect[2], rect[3])
  const x = Math.min(ax, bx)
  const y = Math.min(ay, by)
  return { x, y, width: Math.abs(bx - ax), height: Math.abs(by - ay) }
}

/** Longest edge of a region picture, in pixels: legible for a vision model, small to send */
const REGION_PICTURE_EDGE = 1600

/**
 * Render only the region of the page, as displayed, to a PNG (base64). The
 * page is drawn through a viewport shifted to the region's corner, so the
 * canvas holds the region alone however large the page is.
 */
export async function renderRegionPng(
  doc: PDFDocumentProxy,
  origIdx: number,
  geom: PageGeom,
  display: DisplayRect,
): Promise<string | null> {
  if (display.width <= 0 || display.height <= 0) return null
  const scale = Math.min(
    4,
    Math.max(1, REGION_PICTURE_EDGE / Math.max(display.width, display.height)),
  )
  try {
    const page = await doc.getPage(origIdx + 1)
    const viewport = page.getViewport({
      scale,
      rotation: ((geom.rot % 360) + 360) % 360,
      offsetX: -display.x * scale,
      offsetY: -display.y * scale,
    })
    const canvas = document.createElement('canvas')
    canvas.width = Math.max(1, Math.ceil(display.width * scale))
    canvas.height = Math.max(1, Math.ceil(display.height * scale))
    await drawPageOnce(page, { canvas, viewport })
    const png = canvas.toDataURL('image/png').split(',')[1]
    return png && png.length > 0 ? png : null
  } catch {
    return null
  }
}
