import { Fragment, useEffect, useRef, useState } from 'react'
import type { ReactElement } from 'react'
import type { PDFDocumentProxy, PDFPageProxy, PageViewport } from 'pdfjs-dist'
import { geomDispSize, pdfRectToCss } from './annotations'
import type { LocalMarkup, PageGeom } from './annotations'
import { DrawLayer } from './DrawLayer'
import type { LocalDrawing } from './DrawLayer'
import { ImageEditLayer } from './ImageEditLayer'
import type { LocalImageEdit } from './ImageEditLayer'
import { summarizeDraw, startNightImageOverlayRender } from './night-image-overlay'
import type { NightImageOverlayPlan } from './night-image-overlay'
import { MarkupOverlay } from './PdfPage'
import { BACKGROUND_TURN, releaseDrawnPage, renderTurn, type RenderTurn } from './render-turns'
import {
  textEditPreviewContent,
  textEditPreviewParts,
  textEraseKey,
  textInsertPreviewStyle,
} from './text-edit-preview'
import type { LocalTextEdit, LocalTextInsert } from './text-edit-preview'
import { STROKE_WIDTH } from './view-config'
import type { StampInput } from '../shared/ipc'

interface RenderTaskHandle {
  promise: Promise<unknown>
  cancel: () => void
}

interface RenderedThumb {
  doc: PDFDocumentProxy
  pageNo: number
  rotationDelta: number
  rasterW: number
  page: PDFPageProxy
  viewport: PageViewport
  dpr: number
  plan: NightImageOverlayPlan | null
  operators: number
}

function releaseCanvasPixels(canvas: HTMLCanvasElement): void {
  canvas.width = 0
  canvas.height = 0
}

/** Thumbnail: rendered once per (doc, page, rotation, raster width) while visible.
 *  Offscreen thumbnails release their canvas allocation and raster again when
 *  shown. rasterW only changes when a sidebar drag ends, so a resize re-rasters
 *  each visible thumb once; while dragging the canvas just CSS-stretches. */
export function PdfThumb({
  doc,
  pageNo,
  rotationDelta,
  visible,
  rasterW,
  nightMode = false,
}: {
  doc: PDFDocumentProxy
  pageNo: number
  rotationDelta: number
  visible: boolean
  rasterW: number
  /** When true, embedded raster images stay un-inverted in a sibling overlay canvas */
  nightMode?: boolean
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const imageCanvasRef = useRef<HTMLCanvasElement>(null)
  const renderedRef = useRef<RenderedThumb | null>(null)
  const renderSettledRef = useRef<Promise<void>>(Promise.resolve())
  const overlaySettledRef = useRef<Promise<void>>(Promise.resolve())
  const [baseVersion, setBaseVersion] = useState(0)

  useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    if (!visible) {
      renderedRef.current = null
      releaseCanvasPixels(canvas)
      const overlay = imageCanvasRef.current
      if (overlay) {
        overlay.hidden = true
        releaseCanvasPixels(overlay)
      }
      return
    }
    const rendered = renderedRef.current
    if (
      rendered?.doc === doc &&
      rendered.pageNo === pageNo &&
      rendered.rotationDelta === rotationDelta &&
      rendered.rasterW === rasterW
    ) {
      return
    }
    renderedRef.current = null
    const overlay = imageCanvasRef.current
    if (overlay) {
      overlay.hidden = true
      releaseCanvasPixels(overlay)
    }
    let disposed = false
    let renderTask: RenderTaskHandle | null = null
    let turn: RenderTurn | null = null
    const previousRenderSettled = renderSettledRef.current
    const renderSettled = (async () => {
      // pdf.js owns the canvas until RenderTask.promise settles, including after
      // cancel(). Never hand the same canvas to the replacement task sooner.
      await previousRenderSettled
      if (disposed) return
      try {
        const page = await doc.getPage(pageNo)
        if (disposed) return
        const rotation = (page.rotate + rotationDelta) % 360
        const scale = rasterW / page.getViewport({ scale: 1, rotation }).width
        const viewport = page.getViewport({ scale, rotation })
        const dpr = Math.min(window.devicePixelRatio || 1, 2)
        turn = renderTurn(BACKGROUND_TURN)
        await turn.ready
        if (disposed) return
        canvas.width = Math.floor(viewport.width * dpr)
        canvas.height = Math.floor(viewport.height * dpr)
        renderTask = page.render({
          canvas,
          viewport,
          transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : undefined,
        })
        const drawn = await renderTask.promise.then(
          () => true,
          () => false,
        )
        // a draw that was cancelled built data too: the turn is kept until that is gone
        const { operators, plan } = summarizeDraw(renderTask)
        renderTask = null
        await releaseDrawnPage(page, operators)
        if (!drawn) {
          if (!disposed) renderedRef.current = null
        } else if (!disposed) {
          renderedRef.current = {
            doc,
            pageNo,
            rotationDelta,
            rasterW,
            page,
            viewport,
            dpr,
            plan,
            operators,
          }
          setBaseVersion((v) => v + 1)
        }
      } catch {
        if (!disposed) renderedRef.current = null
      } finally {
        renderTask = null
        turn?.done()
      }
    })()
    renderSettledRef.current = renderSettled
    return () => {
      disposed = true
      renderTask?.cancel()
      turn?.leave()
    }
  }, [doc, pageNo, rotationDelta, visible, rasterW])

  useEffect(() => {
    const baseCanvas = canvasRef.current
    const imageCanvas = imageCanvasRef.current
    const rendered = renderedRef.current
    if (!nightMode || !visible || !baseCanvas || !imageCanvas || !rendered?.plan) {
      if (imageCanvas) {
        imageCanvas.hidden = true
        releaseCanvasPixels(imageCanvas)
      }
      return
    }
    const plan = rendered.plan
    let disposed = false
    let overlayTask: RenderTaskHandle | null = null
    let turn: RenderTurn | null = null
    const previousOverlaySettled = overlaySettledRef.current
    const overlaySettled = (async () => {
      await previousOverlaySettled
      if (disposed || renderedRef.current !== rendered) return
      turn = renderTurn(BACKGROUND_TURN)
      try {
        await turn.ready
      } catch {
        return
      }
      let handle: ReturnType<typeof startNightImageOverlayRender> = null
      try {
        if (!disposed && renderedRef.current === rendered) {
          handle = startNightImageOverlayRender({
            page: rendered.page,
            baseCanvas,
            imageCanvas,
            viewport: rendered.viewport,
            dpr: rendered.dpr,
            plan,
          })
        }
      } finally {
        if (!handle) turn.done()
      }
      if (!handle) return
      overlayTask = handle.task
      try {
        await handle.promise
        if (!disposed && renderedRef.current === rendered) {
          imageCanvas.hidden = false
        }
      } catch {
        if (!disposed) {
          imageCanvas.hidden = true
          releaseCanvasPixels(imageCanvas)
        }
      } finally {
        overlayTask = null
        if (disposed) {
          imageCanvas.hidden = true
          releaseCanvasPixels(imageCanvas)
        }
        await releaseDrawnPage(rendered.page, rendered.operators).finally(turn.done)
      }
    })()
    overlaySettledRef.current = overlaySettled
    return () => {
      disposed = true
      turn?.leave()
      if (overlayTask) {
        overlayTask.cancel()
      } else {
        imageCanvas.hidden = true
        releaseCanvasPixels(imageCanvas)
      }
    }
  }, [nightMode, visible, baseVersion])

  // Capture the nodes: React may clear refs before passive unmount cleanup runs.
  useEffect(() => {
    const canvas = canvasRef.current
    const imageCanvas = imageCanvasRef.current
    return () => {
      if (canvas) releaseCanvasPixels(canvas)
      if (imageCanvas) releaseCanvasPixels(imageCanvas)
    }
  }, [])

  return (
    <>
      <canvas ref={canvasRef} style={{ width: '100%' }} />
      {nightMode && <canvas ref={imageCanvasRef} className="pdf-night-images" hidden />}
    </>
  )
}

export interface ThumbMenu {
  x: number
  y: number
  /** null = opened on the pane gap rather than a page; insert-only menu */
  origIdx: number | null
  /** gap menus: page the insert goes after (null = before the first page) */
  afterOrigIdx?: number | null
}

/** Read-only mirror of the pending-edit overlays, scaled into a page thumbnail so the
 *  sidebar tracks unsaved edits like the canvas does. Children render at scale 1 (display
 *  coords) and the container scales down; CSS kills all inner pointer events so thumbnail
 *  click/drag/context-menu behavior is untouched. */
export function ThumbPendingOverlay({
  geom,
  k,
  markups,
  drawings,
  textEdits,
  erasedText,
  textInserts,
  imageEdits,
  stamps,
}: {
  geom: PageGeom
  k: number
  markups: LocalMarkup[]
  drawings: LocalDrawing[]
  textEdits: LocalTextEdit[]
  /** textEraseKey of runs the page's live render already erased */
  erasedText?: Set<string>
  textInserts: LocalTextInsert[]
  imageEdits: LocalImageEdit[]
  stamps: StampInput[]
}): ReactElement {
  const disp = geomDispSize(geom)
  const noop = () => {}
  return (
    <div
      className="pdf-thumb-overlay"
      style={{ width: disp.width, height: disp.height, transform: `scale(${k})` }}
    >
      {imageEdits.length > 0 && (
        <ImageEditLayer
          geom={geom}
          scale={1}
          edits={imageEdits}
          existing={[]}
          selectedId={null}
          selectedKey={null}
          editHint=""
          onSelectEdit={noop}
          onSelectExisting={noop}
        />
      )}
      {stamps.map((s, si) => (
        <img
          key={si}
          className="pdf-stamp-preview"
          src={`data:image/png;base64,${s.image}`}
          alt=""
          style={{ ...pdfRectToCss(geom, s.rect, 1), opacity: s.opacity ?? 1 }}
        />
      ))}
      <MarkupOverlay markups={markups} geom={geom} scale={1} selectedId={null} />
      {drawings.length > 0 && (
        <DrawLayer
          geom={geom}
          scale={1}
          pageWidth={disp.width}
          pageHeight={disp.height}
          drawings={drawings}
          savedNotes={[]}
          activeNoteKey={null}
          noteOpenTitle=""
          tool={null}
          color={[0, 0, 0]}
          strokeWidth={STROKE_WIDTH}
          selectedId={null}
          selectTitle=""
          onCommit={noop}
          onNoteAt={noop}
          onNoteOpen={noop}
          onSelect={noop}
        />
      )}
      {textInserts.map((insert) => (
        <div
          key={insert.id}
          className="pdf-textinsert-preview"
          style={textInsertPreviewStyle(insert, geom, 1)}
        >
          {insert.input.text}
        </div>
      ))}
      {textEdits.map((te) => {
        const { style, coverStyle } = textEditPreviewParts(
          te,
          geom,
          1,
          !!erasedText?.has(textEraseKey(te.input)),
        )
        return (
          <Fragment key={te.id}>
            {coverStyle && <div className="pdf-textedit-cover" style={coverStyle} />}
            <div className="pdf-textedit-preview" style={style}>
              {textEditPreviewContent(te, 1)}
            </div>
          </Fragment>
        )
      })}
    </div>
  )
}
