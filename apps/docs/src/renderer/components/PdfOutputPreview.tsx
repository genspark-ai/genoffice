import { useEffect, useRef, useState } from 'react'
import type { PDFDocumentProxy, RenderTask } from 'pdfjs-dist'
import { useI18n } from '../i18n/locale'
import { PagePreviewToolbar } from './PagePreviewToolbar'

interface PageSize {
  width: number
  height: number
}

const cssPixelsPerPoint = 96 / 72

function PdfSheet({
  document,
  page,
  scroll,
  initialSize,
}: {
  document: PDFDocumentProxy
  page: number
  scroll: HTMLElement | null
  initialSize: PageSize
}) {
  const paper = useRef<HTMLDivElement>(null)
  const canvas = useRef<HTMLCanvasElement>(null)
  const [size, setSize] = useState(initialSize)
  const [visible, setVisible] = useState(page === 1)
  const [painted, setPainted] = useState(false)
  const [failed, setFailed] = useState(false)
  const { t } = useI18n()

  useEffect(() => {
    const element = paper.current
    if (!scroll || !element) return
    const observer = new IntersectionObserver(([entry]) => setVisible(entry.isIntersecting), {
      root: scroll,
      rootMargin: '350px 0px',
    })
    observer.observe(element)
    return () => observer.disconnect()
  }, [scroll])

  useEffect(() => {
    const surface = canvas.current
    if (!visible || !surface) return
    let stopped = false
    let render: RenderTask | undefined
    void document
      .getPage(page)
      .then(async (sheet) => {
        if (stopped) return
        const { width, height } = sheet.getViewport({ scale: cssPixelsPerPoint })
        setSize({ width, height })
        const viewport = sheet.getViewport({
          scale: cssPixelsPerPoint * Math.min(window.devicePixelRatio || 1, 2),
        })
        surface.width = Math.ceil(viewport.width)
        surface.height = Math.ceil(viewport.height)
        render = sheet.render({ canvas: surface, viewport })
        try {
          await render.promise
          if (!stopped) setPainted(true)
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
      setPainted(false)
    }
  }, [document, page, visible])

  return (
    <div
      ref={paper}
      className="pv-page"
      style={{
        width: `min(${size.width}px, calc(100% - 32px))`,
        aspectRatio: size.width / size.height,
      }}
    >
      {failed ? (
        <p role="alert">{t('appPreviewUnavailable')}</p>
      ) : (
        visible && (
          <canvas ref={canvas} hidden={!painted} aria-label={t('appNavPage', { n: page })} />
        )
      )}
    </div>
  )
}

export function PdfOutputPreview({
  bytes,
  close,
  onExport,
}: {
  bytes: Uint8Array
  close(): void
  onExport(): void
}) {
  const { t } = useI18n()
  const panel = useRef<HTMLElement>(null)
  const [scroll, setScroll] = useState<HTMLDivElement | null>(null)
  const [pdf, setPdf] = useState<{ document: PDFDocumentProxy; initialSize: PageSize }>()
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
      const first = await document.getPage(1)
      const { width, height } = first.getViewport({ scale: cssPixelsPerPoint })
      if (!disposed) setPdf({ document, initialSize: { width, height } })
    })().catch(() => {
      if (!disposed) setFailed(true)
    })
    return () => {
      disposed = true
      destroy?.()
    }
  }, [bytes])

  useEffect(() => {
    const previous = document.activeElement
    panel.current?.focus()
    return () => {
      if (previous instanceof HTMLElement) previous.focus()
    }
  }, [])

  return (
    <section
      ref={panel}
      className="doc-output-preview"
      aria-label={t('appPaginationPreview')}
      tabIndex={-1}
      onKeyDown={(event) => {
        if (event.key === 'Escape') {
          event.stopPropagation()
          close()
        }
      }}
    >
      <PagePreviewToolbar
        pages={pdf?.document.numPages ?? 0}
        onClose={close}
        onExport={onExport}
        exportDisabled={!pdf}
      />
      <div className="pv-scroll" ref={setScroll}>
        {failed && <p role="alert">{t('appPreviewUnavailable')}</p>}
        {pdf &&
          Array.from({ length: pdf.document.numPages }, (_, index) => (
            <PdfSheet
              key={index}
              document={pdf.document}
              initialSize={pdf.initialSize}
              scroll={scroll}
              page={index + 1}
            />
          ))}
      </div>
    </section>
  )
}
