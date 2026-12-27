/** The print dialog's preview: one printed sheet at a time, its paper size, and a way through the sheets. */
import { useEffect, useRef, useState } from 'react'
import { rangeAt } from '@genoffice/ui'
import { FluentIcon } from './ribbon/fluent-icon'
import type { PDFDocumentProxy, RenderTask } from 'pdfjs-dist'
import { useI18n } from './i18n/locale'
import { openPdfFile } from './open-document'
import type { PrintPreviewSource } from './usePrintJob'
import { jobPaper, placeOnJobPaper } from '../shared/print-layout'

/** the room for the sheet until the pane is measured, CSS pixels */
const DEFAULT_ROOM = { width: 300, height: 320 }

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
  const [room, setRoom] = useState(DEFAULT_ROOM)
  const roomRef = useRef<HTMLDivElement | null>(null)
  const canvasRef = useRef<HTMLCanvasElement | null>(null)

  useEffect(() => {
    if (!roomRef.current || typeof ResizeObserver === 'undefined') return
    const observer = new ResizeObserver(([entry]) => {
      const { width, height } = entry!.contentRect
      if (width > 0 && height > 0) setRoom({ width, height })
    })
    observer.observe(roomRef.current)
    return () => observer.disconnect()
  }, [])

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
        const fit = Math.min(room.width / sheet.width, room.height / sheet.height)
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
  }, [doc, pageNumber, firstNumber, room])

  const number = new Intl.NumberFormat(lang, { maximumFractionDigits: 2 })
  const name = sheetSize && paperName(sheetSize.width, sheetSize.height)
  const size =
    sheetSize &&
    `${name ? `${name} · ` : ''}${number.format(sheetSize.width / 72)} × ${number.format(sheetSize.height / 72)} in`

  const ready = doc !== null && count > 0
  const position = t('printPreviewSheet', { i: shown + 1, n: count })
  return (
    <div className="pdf-print-pane">
      {ready && <div className="pdf-print-paper-size">{size}</div>}
      <div className="pdf-print-room" ref={roomRef}>
        {ready ? (
          <canvas ref={canvasRef} className={`pdf-print-sheet${grayscale ? ' grayscale' : ''}`} />
        ) : (
          t('printPreviewNone')
        )}
      </div>
      {ready && (
        <div className="pdf-print-nav">
          <input
            type="range"
            min={0}
            max={Math.max(0, count - 1)}
            value={shown}
            style={rangeAt(shown, 0, count - 1)}
            disabled={count < 2}
            aria-label={t('printPreview')}
            aria-valuetext={position}
            onChange={(e) => setIndex(Number(e.target.value))}
          />
          <button
            type="button"
            aria-label={t('printPrevSheet')}
            title={t('printPrevSheet')}
            disabled={shown === 0}
            onClick={() => setIndex(shown - 1)}
          >
            <FluentIcon name="previous" size={16} />
          </button>
          <span title={position}>
            {shown + 1} / {count}
          </span>
          <button
            type="button"
            aria-label={t('printNextSheet')}
            title={t('printNextSheet')}
            disabled={shown >= count - 1}
            onClick={() => setIndex(shown + 1)}
          >
            <FluentIcon name="next" size={16} />
          </button>
        </div>
      )}
    </div>
  )
}
