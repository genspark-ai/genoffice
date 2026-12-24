import { annotRect, openMatchingAnnot } from './annot-delete'
import { chainPdfium, loadPdfium, withDocument } from './text-edit'
import type { Pdfium } from './text-edit'
import type { AnnotDeleteInput, SavedStampPicture } from '../shared/ipc'

const FPDF_BITMAP_BGRA = 4
const MAX_SIDE = 2048

/** Turn a straight RGBA picture clockwise by quarter turns */
export function turnRgba(
  rgba: Uint8Array,
  width: number,
  height: number,
  turns: number,
): SavedStampPicture {
  const n = ((turns % 4) + 4) % 4
  if (n === 0) return { width, height, rgba }
  const w = n === 2 ? width : height
  const h = n === 2 ? height : width
  const out = new Uint8Array(rgba.length)
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const tx = n === 1 ? height - 1 - y : n === 2 ? width - 1 - x : y
      const ty = n === 1 ? x : n === 2 ? height - 1 - y : width - 1 - x
      out.set(rgba.subarray((y * width + x) * 4, (y * width + x) * 4 + 4), (ty * w + tx) * 4)
    }
  }
  return { width: w, height: h, rgba: out }
}

const UNITS = 100

/** A point of the page in user space, as the page is shown (its /Rotate applied, y down) */
function shown(m: Pdfium, page: number, x: number, y: number): [number, number] {
  const out = m._malloc(8)
  try {
    const w = Math.round(m._FPDF_GetPageWidthF(page) * UNITS)
    const h = Math.round(m._FPDF_GetPageHeightF(page) * UNITS)
    m._FPDF_PageToDevice(page, 0, 0, w, h, 0, x, y, out, out + 4)
    return [m.HEAP32[out >> 2]! / UNITS, m.HEAP32[(out >> 2) + 1]! / UNITS]
  } finally {
    m._free(out)
  }
}

/**
 * A saved stamp annotation drawn alone, upright as the page shows it, so the editor
 * can move the picture itself rather than a frame over the page raster. Null when
 * the annotation is not found or has nothing to draw.
 */
export function renderSavedStamp(
  bytes: Uint8Array,
  request: { annot: AnnotDeleteInput; pxSize: number; rotate: number },
): Promise<SavedStampPicture | null> {
  const { annot: target, pxSize, rotate } = request
  return chainPdfium(async () => {
    const m = await loadPdfium()
    return withDocument(m, bytes, async (doc) => {
      const page = m._FPDF_LoadPage(doc, target.pageIndex)
      if (!page) return null
      const annot = openMatchingAnnot(m, page, target)
      try {
        const rect = annot ? annotRect(m, annot) : null
        if (!annot || !rect) return null
        const [x1, y1] = shown(m, page, rect[0], rect[1])
        const [x2, y2] = shown(m, page, rect[2], rect[3])
        const left = Math.min(x1, x2)
        const top = Math.min(y1, y2)
        const rw = Math.abs(x2 - x1)
        const rh = Math.abs(y2 - y1)
        if (!(rw > 0) || !(rh > 0) || !(pxSize > 0)) return null
        const k = Math.min(pxSize, MAX_SIDE) / Math.max(rw, rh)
        const w = Math.max(1, Math.round(rw * k))
        const h = Math.max(1, Math.round(rh * k))
        const buf = m._malloc(w * h * 4)
        const matrix = m._malloc(24)
        const bmp = m._FPDFBitmap_CreateEx(w, h, FPDF_BITMAP_BGRA, buf, w * 4)
        try {
          if (!bmp) return null
          m._FPDFBitmap_FillRect(bmp, 0, 0, w, h, 0)
          // the matrix acts on the page as shown at one unit a point, y down
          m.HEAPF32.set([w / rw, 0, 0, h / rh, (-left * w) / rw, (-top * h) / rh], matrix >> 2)
          if (!m._EPDF_RenderAnnotBitmap(bmp, page, annot, 0, matrix, 0)) return null
          const rgba = new Uint8Array(m.HEAPU8.subarray(buf, buf + w * h * 4))
          for (let i = 0; i < rgba.length; i += 4) {
            const b = rgba[i]!
            rgba[i] = rgba[i + 2]!
            rgba[i + 2] = b
          }
          if (!rgba.some((v, i) => i % 4 === 3 && v > 0)) return null
          return turnRgba(rgba, w, h, rotate)
        } finally {
          if (bmp) m._FPDFBitmap_Destroy(bmp)
          m._free(matrix)
          m._free(buf)
        }
      } finally {
        if (annot) m._FPDFPage_CloseAnnot(annot)
        m._FPDF_ClosePage(page)
      }
    })
  })
}
