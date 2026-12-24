/** The print dialog's preview: one printed sheet at a time, its paper size, and a way through the sheets. */
import { useEffect, useRef, useState } from 'react'
import { FluentIcon } from './ribbon/fluent-icon'
import type { PDFDocumentProxy, RenderTask } from 'pdfjs-dist'
import { useI18n } from './i18n/locale'
import { openPdfFile } from './open-document'
import type { PrintPreviewSource } from './usePrintJob'
import { jobPaper, placeOnJobPaper } from '../shared/print-layout'

/** the preview box, CSS pixels */
const BOX_W = 300
const BOX_H = 320

const PAPER_NAMES: [string, number, number][] = [
  ['A3', 841.89, 1190.55],
  ['A4', 595.28, 841.89],
  ['A5', 419.53, 595.28],
  ['Letter', 612, 792],
  ['Legal', 612, 1008],
]

/** "A4", "Letter"… when the sheet is one of the papers, either way round */
function paperName(width: number, height: number): string | null {
  const [short, long] = width < height ? [width, height] : [height, width]
  const hit = PAPER_NAMES.find(([, w, h]) => Math.abs(w - short) < 2 && Math.abs(h - long) < 2)
  return hit ? hit[0] : null
}

export function PrintPreview({
  source,
  grayscale,
}: {
  source: PrintPreviewSource | null
  grayscale: boolean
}) {
  const { t, lang } = useI18n()
  const [doc, setDoc] = useState<PDFDocumentProxy | null>(null)
  const [reopened, setReopened] = useState(0)
  const [index, setIndex] = useState(0)
  const [sheetSize, setSheetSize] = useState<{ width: number; height: number } | null>(null)
  const canvasRef = useRef<HTMLCanvasElement | null>(null)

  useEffect(() => {
    if (!source) {
      setDoc(null)
      return
    }
    let cancelled = false
    let close: (() => void) | null = null
    const gone = (): void => {
      if (!cancelled) setDoc(null)
    }
    void openPdfFile(window.pdfApi, source.path)
      .then((opened) => {
        if (cancelled) {
          opened.close()
          return
        }
        close = opened.close
        setDoc(opened.doc)
        // the file was rewritten (a save, or newer sheets): the page shown stays up while it is opened anew
        opened.replaced.catch(() => {
          if (!cancelled) setReopened((n) => n + 1)
        })
      })
      .catch(gone)
    return () => {
      cancelled = true
      close?.()
    }
  }, [source, reopened])

  const pages = doc ? (source?.pages ?? Array.from({ length: doc.numPages }, (_x, i) => i + 1)) : []
  const count = pages.length
  const shown = Math.min(index, Math.max(0, count - 1))

  const pageNumber = pages[shown]
  const firstNumber = source?.onePaper ? pages[0] : undefined

  useEffect(() => {
    const canvas = canvasRef.current
    if (!doc || !canvas || pageNumber === undefined) return
    let task: RenderTask | null = null
    let cancelled = false
    void (async () => {
      try {
        const page = await doc.getPage(pageNumber)
        if (cancelled) return
        const unit = page.getViewport({ scale: 1 })
        // the sheet as it is read: the page itself, or the job's paper with the
        // page placed (and the paper turned) as the print puts it there
        let placed = { scale: 1, sheet: { width: unit.width, height: unit.height }, x: 0, y: 0 }
        if (firstNumber !== undefined) {
          const first =
            firstNumber === pageNumber
              ? unit
              : (await doc.getPage(firstNumber)).getViewport({ scale: 1 })
          if (cancelled) return
          placed = placeOnJobPaper(unit, jobPaper(first))
        }
        const { sheet } = placed
        setSheetSize(sheet)
        const fit = Math.min(BOX_W / sheet.width, BOX_H / sheet.height)
        const dpr = window.devicePixelRatio || 1
        const k = fit * dpr
        const viewport = page.getViewport({ scale: placed.scale * k })
        canvas.width = Math.floor(sheet.width * k)
        canvas.height = Math.floor(sheet.height * k)
        canvas.style.width = `${Math.floor(canvas.width / dpr)}px`
        canvas.style.height = `${Math.floor(canvas.height / dpr)}px`
        task = page.render({
          canvas,
          viewport,
          transform: [1, 0, 0, 1, placed.x * k, placed.y * k],
        })
        await task.promise
      } catch {
        // a destroyed document or a cancelled render: the next effect paints again
      }
    })()
    return () => {
      cancelled = true
      task?.cancel()
    }
  }, [doc, pageNumber, firstNumber])

  const number = new Intl.NumberFormat(lang, { maximumFractionDigits: 2 })
  const name = sheetSize && paperName(sheetSize.width, sheetSize.height)
  const size =
    sheetSize &&
    `${name ? `${name} · ` : ''}${number.format(sheetSize.width / 72)} × ${number.format(sheetSize.height / 72)} in`

  return (
    <div className="pdf-print-preview">
      {doc && count > 0 ? (
        <>
          <div className="pdf-print-preview-size">{size}</div>
          <div className="pdf-print-preview-box">
            <canvas
              ref={canvasRef}
              className={`pdf-print-preview-sheet${grayscale ? ' grayscale' : ''}`}
            />
          </div>
          <div className="pdf-print-preview-nav">
            <button
              type="button"
              className="pdf-modal-btn"
              aria-label={t('printPrevSheet')}
              disabled={shown === 0}
              onClick={() => setIndex(shown - 1)}
            >
              <FluentIcon name="previous" size={16} />
            </button>
            <input
              type="range"
              min={0}
              max={Math.max(0, count - 1)}
              value={shown}
              disabled={count < 2}
              aria-label={t('printPreview')}
              onChange={(e) => setIndex(Number(e.target.value))}
            />
            <button
              type="button"
              className="pdf-modal-btn"
              aria-label={t('printNextSheet')}
              disabled={shown >= count - 1}
              onClick={() => setIndex(shown + 1)}
            >
              <FluentIcon name="next" size={16} />
            </button>
          </div>
          <div className="pdf-print-preview-count">
            {t('printPreviewSheet', { i: shown + 1, n: count })}
          </div>
        </>
      ) : (
        <div className="pdf-print-preview-none">{t('printPreviewNone')}</div>
      )}
    </div>
  )
}
