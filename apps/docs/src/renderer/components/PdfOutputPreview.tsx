import { useEffect, useRef, useState } from 'react'
import type { PDFDocumentProxy, RenderTask } from 'pdfjs-dist'
import { pdfOutputLabels } from '../../shared/pdf-output-labels'
import { useI18n } from '../i18n/locale'

export function PdfOutputPreview({ bytes, close }: { bytes: Uint8Array; close(): void }) {
  const { t, lang } = useI18n()
  const previewLabel = `PDF · ${pdfOutputLabels(lang).preview}`
  const canvas = useRef<HTMLCanvasElement>(null)
  const [pdf, setPdf] = useState<PDFDocumentProxy>()
  const [page, setPage] = useState(1)
  const [paintedPage, setPaintedPage] = useState<number>()
  const [failed, setFailed] = useState(false)
  useEffect(() => {
    let disposed = false
    let destroy: (() => void) | undefined
    void (async () => {
      const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
      const { default: worker } = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url')
      if (disposed) return
      pdfjs.GlobalWorkerOptions.workerSrc = worker
      const task = pdfjs.getDocument({ data: bytes.slice(), useWasm: false })
      destroy = () => {
        void task.destroy().catch(() => {})
      }
      const document = await task.promise
      if (!disposed) setPdf(document)
    })().catch(() => {
      if (!disposed) setFailed(true)
    })
    return () => {
      disposed = true
      destroy?.()
    }
  }, [bytes])

  useEffect(() => {
    const surface = canvas.current
    if (!pdf || !surface) return
    let stopped = false
    let render: RenderTask | undefined
    void pdf
      .getPage(page)
      .then(async (sheet) => {
        if (stopped) return
        const size = sheet.getViewport({ scale: 1 })
        const display = Math.min(1.5, 900 / size.width)
        const scale = Math.min(window.devicePixelRatio || 1, 2)
        const viewport = sheet.getViewport({ scale: display * scale })
        surface.width = Math.ceil(viewport.width)
        surface.height = Math.ceil(viewport.height)
        surface.style.width = `${viewport.width / scale}px`
        surface.style.height = `${viewport.height / scale}px`
        render = sheet.render({ canvas: surface, viewport })
        try {
          await render.promise
          if (!stopped) setPaintedPage(page)
        } finally {
          sheet.cleanup()
        }
      })
      .catch(() => {
        if (!stopped) setFailed(true)
      })
    return () => {
      stopped = true
      render?.cancel()
    }
  }, [pdf, page])

  return (
    <dialog
      ref={(element) => {
        if (element && !element.open) element.showModal()
      }}
      className="doc-output-preview"
      aria-label={previewLabel}
      onCancel={(event) => {
        event.preventDefault()
        close()
      }}
    >
      <header>
        <strong>{previewLabel}</strong>
        {pdf && (
          <nav aria-label={previewLabel}>
            <button
              type="button"
              aria-label={t('appPrintPrevPage')}
              disabled={page <= 1}
              onClick={() => setPage(page - 1)}
            >
              ‹
            </button>
            <span>
              {page} / {pdf.numPages}
            </span>
            <button
              type="button"
              aria-label={t('appPrintNextPage')}
              disabled={page >= pdf.numPages}
              onClick={() => setPage(page + 1)}
            >
              ›
            </button>
          </nav>
        )}
        <button type="button" onClick={close}>
          {t('appClose')}
        </button>
      </header>
      {failed ? (
        <p role="alert">{t('appPreviewUnavailable')}</p>
      ) : (
        <div className="doc-output-preview-page">
          {paintedPage !== page && <progress aria-label={previewLabel} />}
          <canvas ref={canvas} hidden={paintedPage !== page} />
        </div>
      )}
    </dialog>
  )
}
