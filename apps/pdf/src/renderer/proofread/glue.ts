/**
 * Search index → @onedesk/pdf-parse page inputs. The pdf app's pdfjs index is
 * the local backend's text layer; this glue only normalizes the two box
 * conventions that meet here:
 *
 * - born-digital items carry the pdfjs transform baseline: y is the text
 *   baseline (y-up), so the glyph run sits roughly [y − 0.2h, y + 0.8h];
 * - OCR overlay entries already store the recognized word box's bottom edge.
 *
 * Rotated runs are dropped (the block clustering skips them anyway, and a
 * tilted quad annotates badly); a phase-two backend replaces this glue with
 * the MinerU adapter's own mapping.
 */
import type { PdfPageTextInput, PdfTextSpanItem } from '@onedesk/pdf-parse'
import type { SearchIndex } from '../search'
import type { PageSize } from '../view-config'

export function buildParsePages(
  index: SearchIndex,
  sizes: readonly PageSize[],
  ocrIndexes: ReadonlySet<number>,
): PdfPageTextInput[] {
  return index.map((entry, i) => {
    const ocr = ocrIndexes.has(i)
    const items: PdfTextSpanItem[] = []
    for (const it of entry.items) {
      if (it.rot) continue
      const size = it.h
      if (size <= 0 || it.end <= it.start) continue
      const yTop = ocr ? it.y + it.h : it.y + it.h * 0.8
      const yBottom = ocr ? it.y : it.y - it.h * 0.2
      items.push({
        start: it.start,
        end: it.end,
        x0: it.x,
        x1: it.x + it.w,
        yTop,
        yBottom,
        size,
      })
    }
    const s = sizes[i]
    return {
      page: i + 1,
      ...(s ? { widthPt: s.width, heightPt: s.height } : {}),
      text: entry.text,
      items,
    }
  })
}
