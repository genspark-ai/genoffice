import { useEffect, useRef, useState } from 'react'
import type { CSSProperties, RefObject } from 'react'
import { AnnotationMode, TextLayer } from 'pdfjs-dist/legacy/build/pdf.mjs'
import type { PDFDocumentProxy, PDFPageProxy, PageViewport, RenderTask } from 'pdfjs-dist'
import { pdfRectToCss, quadToRect } from './annotations'
import type { LocalMarkup, PageGeom } from './annotations'
import {
  planNightImageOverlay,
  readRenderOperatorList,
  startNightImageOverlayRender,
} from './night-image-overlay'
import type { NightImageOverlayPlan } from './night-image-overlay'
import { MAX_PAGE_RENDER_PIXELS } from './view-config'

function smoothPageImageUpscaling(context: CanvasRenderingContext2D): () => void {
  const drawImage = context.drawImage
  context.drawImage = (...args: [CanvasImageSource, ...number[]]) => {
    const [, , , sourceWidth, sourceHeight, , , destWidth, destHeight] = args
    // PDF.js disables interpolation at high zoom for images without /Interpolate.
    // Smooth enlarged image draws on the viewer canvas, including scanned text.
    if (!context.imageSmoothingEnabled && args.length === 9) {
      const { a, b, c, d } = context.getTransform()
      if (
        Math.abs(destWidth) * Math.hypot(a, b) > Math.abs(sourceWidth) ||
        Math.abs(destHeight) * Math.hypot(c, d) > Math.abs(sourceHeight)
      ) {
        context.imageSmoothingEnabled = true
        try {
          Reflect.apply(drawImage, context, args)
        } finally {
          context.imageSmoothingEnabled = false
        }
        return
      }
    }
    Reflect.apply(drawImage, context, args)
  }
  return () => {
    context.drawImage = drawImage
  }
}

/** Which items in the container are within the (expanded) viewport — shared lazy-render basis
    for pages/thumbnails. Rebuild the observer when enabled flips (sidebar toggles unmount/remount the root) */
export function useVisibleSet(
  rootRef: RefObject<HTMLElement | null>,
  count: number,
  rootMargin: string,
  enabled = true,
): { visible: Set<number>; setItemRef: (idx: number) => (el: HTMLElement | null) => void } {
  const [visible, setVisible] = useState<Set<number>>(new Set())
  const itemRefs = useRef<(HTMLElement | null)[]>([])
  useEffect(() => {
    const root = rootRef.current
    if (!enabled || !root || count === 0) return
    const io = new IntersectionObserver(
      (entries) => {
        setVisible((prev) => {
          const next = new Set(prev)
          for (const e of entries) {
            const idx = Number((e.target as HTMLElement).dataset.idx)
            if (e.isIntersecting) next.add(idx)
            else next.delete(idx)
          }
          return next
        })
      },
      { root, rootMargin },
    )
    for (const el of itemRefs.current) if (el) io.observe(el)
    return () => io.disconnect()
  }, [rootRef, count, rootMargin, enabled])
  return {
    visible,
    setItemRef: (idx) => (el) => {
      itemRefs.current[idx] = el
    },
  }
}

interface RenderedPageBase {
  page: PDFPageProxy
  baseCanvas: HTMLCanvasElement
  viewport: PageViewport
  dpr: number
  plan: NightImageOverlayPlan | null
  hasOverlay: boolean
}

function releaseCanvasPixels(canvas: HTMLCanvasElement): void {
  canvas.width = 0
  canvas.height = 0
}

function removeNightOverlayCanvases(holder: HTMLElement): void {
  for (const el of holder.querySelectorAll<HTMLCanvasElement>('canvas.pdf-night-images')) {
    releaseCanvasPixels(el)
    el.remove()
  }
}

function createNightOverlayCanvas(viewport: PageViewport): HTMLCanvasElement {
  const canvas = document.createElement('canvas')
  canvas.className = 'pdf-night-images'
  canvas.style.width = `${Math.floor(viewport.width)}px`
  canvas.style.height = `${Math.floor(viewport.height)}px`
  return canvas
}

/** Single page: renders canvas + text layer (select/copy) when visible, released once off-viewport */
export function PdfPage({
  doc,
  pageNo,
  scale,
  rotationDelta,
  visible,
  nightMode = false,
  onRenderState,
}: {
  doc: PDFDocumentProxy
  pageNo: number
  scale: number
  /** Unsaved rotation delta (clockwise degrees) */
  rotationDelta: number
  visible: boolean
  /** When true, embedded raster images stay un-inverted in a sibling overlay canvas */
  nightMode?: boolean
  onRenderState: (doc: PDFDocumentProxy, pageNo: number, pending: boolean) => void
}) {
  const holderRef = useRef<HTMLDivElement>(null)
  const nightModeRef = useRef(nightMode)
  nightModeRef.current = nightMode
  const renderedRef = useRef<RenderedPageBase | null>(null)

  useEffect(() => {
    const holder = holderRef.current
    if (!holder) return
    // Offscreen pages still release their bitmap. For an in-place rerender (save
    // reload, zoom, rotation), keep the previous canvas visible until its replacement
    // is fully rendered so the page never flashes white between document instances.
    if (!visible) {
      renderedRef.current = null
      for (const el of holder.querySelectorAll<HTMLCanvasElement>('canvas')) {
        releaseCanvasPixels(el)
      }
      holder.replaceChildren()
      // A page captured by the post-save barrier may scroll out before its replacement
      // renders. Its overlays are no longer mounted, so treat the cleared offscreen page
      // as settled instead of making the whole document wait for the timeout.
      onRenderState(doc, pageNo, false)
      return
    }
    // Visibility may change while a save reload is running. Register newly visible
    // pages dynamically so global preview cleanup cannot outrun their bitmap swap.
    onRenderState(doc, pageNo, true)
    let cancelled = false
    let renderTask: RenderTask | null = null
    let imageTask: RenderTask | null = null
    void (async () => {
      const page = await doc.getPage(pageNo)
      if (cancelled) return
      const viewport = page.getViewport({ scale, rotation: (page.rotate + rotationDelta) % 360 })
      // Cap at 2x: on hi-dpi screens a 3x-dpr full-page bitmap doubles memory with no visible gain.
      // Deep zoom trades dpr for the pixel budget instead — the page is already magnified.
      const dpr = Math.min(
        window.devicePixelRatio || 1,
        2,
        Math.sqrt(MAX_PAGE_RENDER_PIXELS / (viewport.width * viewport.height)),
      )
      const canvas = document.createElement('canvas')
      canvas.width = Math.floor(viewport.width * dpr)
      canvas.height = Math.floor(viewport.height * dpr)
      canvas.style.width = `${Math.floor(viewport.width)}px`
      canvas.style.height = `${Math.floor(viewport.height)}px`
      const context = canvas.getContext('2d', { alpha: false, willReadFrequently: true })
      const restoreDrawImage = context && smoothPageImageUpscaling(context)
      try {
        renderTask = page.render({
          canvas,
          viewport,
          // FormLayer renders interactive widgets as HTML. Exclude their saved appearance
          // streams from the page bitmap or filled values are drawn twice after a reload.
          annotationMode: AnnotationMode.ENABLE_FORMS,
          transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : undefined,
        })
        await renderTask.promise
      } catch {
        releaseCanvasPixels(canvas)
        return // cancelled
      } finally {
        restoreDrawImage?.()
      }
      if (cancelled) {
        releaseCanvasPixels(canvas)
        return
      }
      const opList = readRenderOperatorList(renderTask)
      const plan = opList ? planNightImageOverlay(opList) : null
      let imageCanvas: HTMLCanvasElement | null = null
      if (nightModeRef.current && plan) {
        const overlay = createNightOverlayCanvas(viewport)
        const handle = startNightImageOverlayRender({
          page,
          baseCanvas: canvas,
          imageCanvas: overlay,
          viewport,
          dpr,
          annotationMode: AnnotationMode.ENABLE_FORMS,
          plan,
          wrapContext: smoothPageImageUpscaling,
        })
        if (handle) {
          imageTask = handle.task
          try {
            await handle.promise
            imageCanvas = overlay
          } catch {
            releaseCanvasPixels(overlay)
            if (cancelled) {
              releaseCanvasPixels(canvas)
              return
            }
          } finally {
            imageTask = null
          }
        }
      }
      if (cancelled) {
        releaseCanvasPixels(canvas)
        if (imageCanvas) releaseCanvasPixels(imageCanvas)
        return
      }
      const attachOverlay = nightModeRef.current && imageCanvas !== null
      if (!attachOverlay && imageCanvas) {
        releaseCanvasPixels(imageCanvas)
        imageCanvas = null
      }
      const textDiv = document.createElement('div')
      textDiv.className = 'textLayer'
      if (attachOverlay && imageCanvas) {
        holder.replaceChildren(canvas, imageCanvas, textDiv)
      } else {
        holder.replaceChildren(canvas, textDiv)
      }
      renderedRef.current = {
        page,
        baseCanvas: canvas,
        viewport,
        dpr,
        plan,
        hasOverlay: attachOverlay,
      }
      // Notify after the bitmap swap, but before the browser paints. A post-save
      // reload uses this to remove the matching edit previews in the same frame.
      onRenderState(doc, pageNo, false)
      const textLayer = new TextLayer({
        textContentSource: page.streamTextContent(),
        container: textDiv,
        viewport,
      })
      try {
        await textLayer.render()
      } catch {
        /* cancelled */
      }
    })()
    return () => {
      cancelled = true
      renderTask?.cancel()
      imageTask?.cancel()
    }
  }, [doc, pageNo, scale, rotationDelta, visible, onRenderState])

  // Sync the un-inverted image overlay when nightMode toggles on an already-rendered page
  // without re-rendering the base canvas or resetting the text layer / selection.
  useEffect(() => {
    const holder = holderRef.current
    const rendered = renderedRef.current
    if (!holder || !visible || !rendered) return
    if (!nightMode) {
      if (rendered.hasOverlay) {
        removeNightOverlayCanvases(holder)
        rendered.hasOverlay = false
      }
      return
    }
    if (!rendered.plan || rendered.hasOverlay) return
    let cancelled = false
    const overlay = createNightOverlayCanvas(rendered.viewport)
    const handle = startNightImageOverlayRender({
      page: rendered.page,
      baseCanvas: rendered.baseCanvas,
      imageCanvas: overlay,
      viewport: rendered.viewport,
      dpr: rendered.dpr,
      annotationMode: AnnotationMode.ENABLE_FORMS,
      plan: rendered.plan,
      wrapContext: smoothPageImageUpscaling,
    })
    if (!handle) return
    void handle.promise
      .then(() => {
        if (cancelled || renderedRef.current !== rendered || !rendered.baseCanvas.isConnected) {
          releaseCanvasPixels(overlay)
          return
        }
        removeNightOverlayCanvases(holder)
        rendered.baseCanvas.after(overlay)
        rendered.hasOverlay = true
      })
      .catch(() => {
        releaseCanvasPixels(overlay)
      })
    return () => {
      cancelled = true
      handle.task.cancel()
    }
  }, [nightMode, visible])

  // Capture the container: React may clear holderRef before passive unmount cleanup runs.
  useEffect(() => {
    const holder = holderRef.current
    return () => {
      renderedRef.current = null
      if (!holder) return
      for (const el of holder.querySelectorAll<HTMLCanvasElement>('canvas')) {
        releaseCanvasPixels(el)
      }
    }
  }, [])

  return <div ref={holderRef} className="pdf-page-content" />
}

/** Overlay for unsaved markups. Purely visual (pointer-events: none) so the text
 *  underneath stays selectable; clicking is handled by the page-level hit test. */
export function MarkupOverlay({
  markups,
  geom,
  scale,
  selectedId,
}: {
  markups: LocalMarkup[]
  geom: PageGeom
  scale: number
  selectedId: string | null
}) {
  return (
    <>
      {markups.flatMap((m) =>
        m.quads.map((q, i) => {
          const [r, g, b] = m.color
          const style: CSSProperties = pdfRectToCss(geom, quadToRect(q), scale)
          if (m.type === 'highlight') {
            style.background = `rgba(${r * 255}, ${g * 255}, ${b * 255}, 0.4)`
          } else if (m.type === 'squiggly') {
            // Wavy line pinned to the quad's bottom edge; the stretched viewBox keeps
            // the wave periodic at any quad width while non-scaling-stroke keeps the
            // stroke 2px at any zoom (matches the saved annotation's appearance)
            const bar = `rgb(${r * 255}, ${g * 255}, ${b * 255})`
            const points = Array.from({ length: 21 }, (_, k) => {
              const y = k % 2 === 0 ? 3 : k % 4 === 1 ? 0.7 : 5.3
              return `${k * 5},${y}`
            }).join(' ')
            return (
              <div
                key={`${m.id}-${i}`}
                className={`pdf-markup pdf-markup-squiggly${m.id === selectedId ? ' pdf-markup-selected' : ''}`}
                style={style}
              >
                <svg
                  width="100%"
                  height="6"
                  viewBox="0 0 100 6"
                  preserveAspectRatio="none"
                  style={{ position: 'absolute', bottom: 0, left: 0, overflow: 'visible' }}
                  aria-hidden
                >
                  <polyline
                    points={points}
                    fill="none"
                    stroke={bar}
                    strokeWidth={2}
                    vectorEffect="non-scaling-stroke"
                  />
                </svg>
              </div>
            )
          } else {
            const bar = `rgb(${r * 255}, ${g * 255}, ${b * 255})`
            if (m.type === 'underline') style.borderBottom = `2px solid ${bar}`
            else style.backgroundImage = `linear-gradient(${bar}, ${bar})`
          }
          return (
            <div
              key={`${m.id}-${i}`}
              className={`pdf-markup pdf-markup-${m.type}${m.id === selectedId ? ' pdf-markup-selected' : ''}`}
              style={style}
            />
          )
        }),
      )}
    </>
  )
}
