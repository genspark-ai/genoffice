/**
 * Picture pixel-edit dialogs shared by the office apps: remove background (tolerance cutout)
 * and crop. Ported from apps/pdf ImageDialogs (itself a port of docs' PictureDialogs); apps
 * pass their own strings through `labels` and import `image-dialogs.css` for the chrome, which
 * draws the look of dialog.css by itself: not every app that shows a picture dialog loads that.
 *
 * Both take the source as a data URL and hand back a base64 PNG (no data: prefix).
 */
import { useCallback, useEffect, useId, useRef, useState } from 'react'
import type {
  CSSProperties,
  KeyboardEvent as ReactKeyboardEvent,
  MouseEvent as ReactMouseEvent,
  ReactElement,
  ReactNode,
  RefObject,
} from 'react'
import { removeBackground, sampleBackgroundColors, type PixelImage, type RGB } from './cutout'
import { SUBJECT_TOLERANCE, cutoutGuardOf, type CutoutGuard } from './cutout-guard'
import { useModalKeys } from './modal-keys'
import { rangeAt } from './range-at'
import { CROP_EDGE_LABELS } from './strings-crop-edges'
import type { Lang } from '@genoffice/i18n'

export interface ImageDialogLabels {
  cancel: string
  apply: string
  applying: string
  loading: string
  loadFailed: string
  processFailed: string
  cutoutTitle: string
  tolerance: string
  cutoutHint: string
  /** the sentence after the hint, with the space before it where the language has one */
  cutoutRemoved: (removedPct: number) => string
  /** under the preview when the result takes nearly the whole picture: it says so and how to help it */
  cutoutAlmostAll: string
  cropTitle: string
  cropHint: string
}

/** Kept region of a crop, as 0..1 fractions of the image (l<r, t<b) */
export interface CropFractions {
  l: number
  t: number
  r: number
  b: number
}

/** Remove-background tolerance (0..100) the slider starts from */
export const DEFAULT_CUTOUT_TOLERANCE = 30

/** Longest side of the preview canvas (px) */
const PREVIEW_MAX = 520
const CROP_HANDLE_GUTTER = 6

const fitPreview = (
  naturalWidth: number,
  naturalHeight: number,
  maxWidth: number,
  maxHeight: number,
): { w: number; h: number } => {
  const scale = Math.min(1, maxWidth / naturalWidth, maxHeight / naturalHeight)
  return {
    w: Math.max(1, Math.round(naturalWidth * scale)),
    h: Math.max(1, Math.round(naturalHeight * scale)),
  }
}

/** Pixel size of a picture that is not decoded yet */
export interface PictureSize {
  width: number
  height: number
}

const cropView = ({ width, height }: PictureSize): { w: number; h: number } =>
  fitPreview(
    width,
    height,
    Math.max(80, Math.min(PREVIEW_MAX, window.innerWidth - 108)),
    Math.max(80, Math.min(PREVIEW_MAX, window.innerHeight - 260)),
  )

/** Checkerboard backdrop visualising transparent areas (document-neutral, not themed) */
const CHECKERBOARD: CSSProperties = {
  background: 'repeating-conic-gradient(#d5d5d5 0% 25%, #ffffff 0% 50%) 0 0 / 16px 16px',
}

const toBase64 = (dataUrl: string): string => dataUrl.split(',')[1] ?? ''

/** Kept region of a decoded image as a base64 PNG (throws on canvas failure) */
export function cropImagePng(img: HTMLImageElement, crop: CropFractions): string {
  const w = img.naturalWidth
  const h = img.naturalHeight
  const sx = Math.round(crop.l * w)
  const sy = Math.round(crop.t * h)
  const sw = Math.max(1, Math.round((crop.r - crop.l) * w))
  const sh = Math.max(1, Math.round((crop.b - crop.t) * h))
  const c = document.createElement('canvas')
  c.width = sw
  c.height = sh
  c.getContext('2d')!.drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh)
  return toBase64(c.toDataURL('image/png'))
}

type ErrorKey = 'loadFailed' | 'processFailed'

/**
 * Apply is disabled until the picture is in, so useModalKeys starts on another
 * control. Once it is in, Apply takes that first focus, unless the user has
 * moved on. Call it after useModalKeys.
 */
function useApplyFocus(modalRef: RefObject<HTMLElement | null>, loaded: boolean) {
  const applyRef = useRef<HTMLButtonElement>(null)
  const firstFocus = useRef<Element | null>(null)
  useEffect(() => {
    firstFocus.current = document.activeElement
  }, [])
  useEffect(() => {
    if (!loaded) return
    const modal = modalRef.current
    const active = document.activeElement
    if (active === firstFocus.current || active === modal || !modal?.contains(active))
      applyRef.current?.focus()
  }, [loaded, modalRef])
  return applyRef
}

/** A sentence about the result under the preview; one that blocks is shown as what went wrong is. */
interface StageNote {
  text: string
  blocks: boolean
}

/** The preview, and under it the room for what went wrong: the dialog has one height in every state. */
function Stage({
  labels,
  title,
  error,
  note,
  loaded,
  style,
  children,
}: {
  labels: ImageDialogLabels
  title: string
  error: ErrorKey | null
  note?: StageNote | null
  loaded: boolean
  style?: CSSProperties
  children: ReactNode
}) {
  const errorId = useId()
  // what went wrong comes first: there is no result to say anything about
  const said = error ? { text: labels[error], blocks: true } : (note ?? null)
  return (
    <>
      <div
        className={`gs-imgdlg-stage${said?.blocks ? ' failed' : ''}`}
        style={{ ...CHECKERBOARD, ...style }}
        role="group"
        aria-label={title}
        aria-describedby={said ? errorId : undefined}
      >
        {children}
        {!loaded && !error && <span className="gs-imgdlg-dim">{labels.loading}</span>}
      </div>
      <div className="gs-imgdlg-error-slot">
        {said && (
          <p
            id={errorId}
            className={said.blocks ? 'gs-imgdlg-error' : 'gs-imgdlg-note'}
            role={said.blocks ? 'alert' : 'status'}
          >
            {said.text}
          </p>
        )}
      </div>
    </>
  )
}

/* ================= Remove background ================= */

export function CutoutDialog({
  labels,
  image,
  size,
  onApply,
  onCancel,
}: {
  labels: ImageDialogLabels
  /** source picture as a data URL */
  image: string
  /** its size, where known: keeps the preview's room while it loads and when it cannot */
  size?: PictureSize | null
  /** background-removed PNG (base64, no data: prefix) */
  onApply: (png: string) => void
  onCancel: () => void
}): ReactElement {
  const [tolerance, setTolerance] = useState(DEFAULT_CUTOUT_TOLERANCE)
  const [loaded, setLoaded] = useState(false)
  const [error, setError] = useState<ErrorKey | null>(null)
  const [removedPct, setRemovedPct] = useState(0)
  const [applying, setApplying] = useState(false)
  /** the result takes nearly the whole picture: Apply is refused, or the sentence alone is shown */
  const [guard, setGuard] = useState<CutoutGuard | null>(null)

  const [room] = useState(
    () => size && fitPreview(size.width, size.height, PREVIEW_MAX, PREVIEW_MAX),
  )

  const canvasRef = useRef<HTMLCanvasElement>(null)
  /** source-resolution pixels (used on apply) */
  const fullRef = useRef<PixelImage | null>(null)
  /** downsampled pixels for the slider's live preview */
  const previewRef = useRef<PixelImage | null>(null)
  /** background representative colours, sampled once at source resolution */
  const bgColorsRef = useRef<RGB[]>([])
  /** judges a result against what the preview shows and what a plain background's tolerance leaves */
  const guardOfRef = useRef<ReturnType<typeof cutoutGuardOf> | null>(null)
  const rafRef = useRef<number | null>(null)

  const renderPreview = useCallback((tol: number) => {
    const pv = previewRef.current
    const canvas = canvasRef.current
    if (!pv || !canvas) return
    const result = removeBackground(pv, tol, bgColorsRef.current)
    canvas.getContext('2d')!.putImageData(new ImageData(result.data, pv.width, pv.height), 0, 0)
    setRemovedPct(Math.round((result.removedCount / (pv.width * pv.height)) * 100))
    setGuard(guardOfRef.current?.(result.data) ?? null)
  }, [])

  useEffect(() => {
    let cancelled = false
    const img = new Image()
    img.onload = () => {
      if (cancelled) return
      const w = img.naturalWidth
      const h = img.naturalHeight
      if (!w || !h) {
        setError('loadFailed')
        return
      }
      const grab = (dw: number, dh: number): PixelImage => {
        const c = document.createElement('canvas')
        c.width = dw
        c.height = dh
        const ctx = c.getContext('2d')!
        ctx.drawImage(img, 0, 0, dw, dh)
        const d = ctx.getImageData(0, 0, dw, dh)
        return { data: d.data, width: dw, height: dh }
      }
      const full = grab(w, h)
      const scale = Math.min(1, PREVIEW_MAX / Math.max(w, h))
      const preview =
        scale < 1
          ? grab(Math.max(1, Math.round(w * scale)), Math.max(1, Math.round(h * scale)))
          : full
      fullRef.current = full
      previewRef.current = preview
      bgColorsRef.current = sampleBackgroundColors(full)
      const colors = bgColorsRef.current
      guardOfRef.current = cutoutGuardOf(
        preview.data,
        removeBackground(preview, SUBJECT_TOLERANCE, colors).data,
        // a scaled-down preview: what it cannot be sure of is asked of the picture itself
        preview === full
          ? undefined
          : {
              data: full.data,
              subject: () => removeBackground(full, SUBJECT_TOLERANCE, colors).data,
            },
      )
      const canvas = canvasRef.current
      if (canvas) {
        canvas.width = preview.width
        canvas.height = preview.height
      }
      setLoaded(true)
      renderPreview(DEFAULT_CUTOUT_TOLERANCE)
    }
    img.onerror = () => {
      if (!cancelled) setError('loadFailed')
    }
    img.src = image
    return () => {
      cancelled = true
    }
  }, [image, renderPreview])

  const onTolerance = (v: number) => {
    setTolerance(v)
    setError(null)
    if (rafRef.current != null) cancelAnimationFrame(rafRef.current)
    rafRef.current = requestAnimationFrame(() => {
      rafRef.current = null
      renderPreview(v)
    })
  }
  useEffect(
    () => () => {
      if (rafRef.current != null) cancelAnimationFrame(rafRef.current)
    },
    [],
  )

  // Esc / Tab / initial focus come from useModalKeys on the backdrop, the same
  // way CropDialog does it.
  const modalKeys = useModalKeys(onCancel, { restoreFocus: true })
  const applyRef = useApplyFocus(modalKeys.ref, loaded)

  const apply = () => {
    const full = fullRef.current
    if (!full || applying || guard === 'block') return
    setApplying(true)
    // let the "processing…" state paint before the heavy recompute
    window.setTimeout(() => {
      try {
        const result = removeBackground(full, tolerance, bgColorsRef.current)
        // what is applied is judged itself: the preview may be a frame behind the slider
        if (guardOfRef.current?.refuses(result.data)) {
          setGuard('block')
          setApplying(false)
          return
        }
        const c = document.createElement('canvas')
        c.width = full.width
        c.height = full.height
        c.getContext('2d')!.putImageData(new ImageData(result.data, full.width, full.height), 0, 0)
        onApply(toBase64(c.toDataURL('image/png')))
      } catch {
        setApplying(false)
        setError('processFailed')
      }
    }, 30)
  }

  return (
    <div className="gs-imgdlg-mask" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div
        className="gs-imgdlg"
        role="dialog"
        aria-modal="true"
        aria-label={labels.cutoutTitle}
        onKeyDown={(e) => {
          if (e.key !== 'Enter' || (e.target as HTMLElement | null)?.closest?.('button')) return
          if (!loaded || error) return
          e.preventDefault()
          apply()
        }}
      >
        <h2 className="gs-imgdlg-title">{labels.cutoutTitle}</h2>
        <div className="gs-imgdlg-body">
          <Stage
            labels={labels}
            title={labels.cutoutTitle}
            error={error}
            note={guard && { text: labels.cutoutAlmostAll, blocks: guard === 'block' }}
            loaded={loaded}
          >
            <canvas
              ref={canvasRef}
              className="gs-imgdlg-cutout"
              width={room?.w}
              height={room?.h}
              style={{
                display: loaded || room ? 'block' : 'none',
                visibility: loaded ? undefined : 'hidden',
              }}
            />
          </Stage>
          <label className="gs-imgdlg-slider">
            <span>{labels.tolerance}</span>
            <input
              type="range"
              min={0}
              max={100}
              step={1}
              value={tolerance}
              style={rangeAt(tolerance, 0, 100)}
              disabled={!loaded || applying}
              onChange={(e) => onTolerance(Number(e.target.value))}
            />
            <span className="gs-imgdlg-slider-value">{tolerance}</span>
          </label>
          <div className="gs-imgdlg-hint">
            {labels.cutoutHint}
            {/* no result, no percentage; its room stays */}
            <span style={{ visibility: loaded && !error ? undefined : 'hidden' }}>
              {labels.cutoutRemoved(removedPct)}
            </span>
          </div>
        </div>
        <div className="gs-imgdlg-actions">
          <button type="button" className="gs-imgdlg-btn" onClick={onCancel} disabled={applying}>
            {labels.cancel}
          </button>
          <button
            type="button"
            className="gs-imgdlg-btn primary"
            ref={applyRef}
            onClick={apply}
            disabled={!loaded || !!error || applying || guard === 'block'}
          >
            {applying ? labels.applying : labels.apply}
          </button>
        </div>
      </div>
    </div>
  )
}

/* ================= Crop ================= */

type CropHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w' | 'move'

export type CropEdge = Exclude<CropHandle, 'move'>

/** minimum crop-box side (preview px), prevents dragging to 0 */
const MIN_CROP_PX = 16
const HANDLES: CropEdge[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']
export const CROP_EDGES = HANDLES
/** keyboard edge nudge as a fraction of the image; Shift takes the coarse step */
export const CROP_EDGE_STEP = 0.01
export const CROP_EDGE_STEP_COARSE = 0.1

/**
 * Move one crop edge by (dx, dy) fractions of the image. Shares the drag
 * clamp so a keyboard nudge and a pointer drag cannot disagree: each side is
 * limited to the image bounds and to MIN_CROP_PX away from its opposite.
 */
export function nudgeCropEdge(
  crop: CropFractions,
  handle: CropEdge,
  dx: number,
  dy: number,
  minW: number,
  minH: number,
): CropFractions {
  let { l, t, r, b } = crop
  if (handle.includes('w')) l = Math.min(Math.max(0, l + dx), r - minW)
  if (handle.includes('e')) r = Math.max(Math.min(1, r + dx), l + minW)
  if (handle.includes('n')) t = Math.min(Math.max(0, t + dy), b - minH)
  if (handle.includes('s')) b = Math.max(Math.min(1, b + dy), t + minH)
  return { l, t, r, b }
}

/** Fraction a handle reports as its slider value: the vertical side for a
 * top/bottom edge (including corners), the horizontal side otherwise. */
export function cropEdgeValue(crop: CropFractions, handle: CropEdge): number {
  if (handle.includes('n')) return crop.t
  if (handle.includes('s')) return crop.b
  if (handle.includes('w')) return crop.l
  return crop.r
}

/** Arrow key to edge nudge, or null when the key does not move this edge. */
export function cropEdgeArrowDelta(
  key: string,
  handle: CropEdge,
  coarse: boolean,
): { dx: number; dy: number } | null {
  const step = coarse ? CROP_EDGE_STEP_COARSE : CROP_EDGE_STEP
  const dx = key === 'ArrowLeft' ? -step : key === 'ArrowRight' ? step : 0
  const dy = key === 'ArrowUp' ? -step : key === 'ArrowDown' ? step : 0
  if (dx === 0 && dy === 0) return null
  const movesX = handle.includes('w') || handle.includes('e')
  const movesY = handle.includes('n') || handle.includes('s')
  if (dx !== 0 && !movesX) return null
  if (dy !== 0 && !movesY) return null
  return { dx: movesX ? dx : 0, dy: movesY ? dy : 0 }
}

const HANDLE_CURSOR: Record<string, string> = {
  nw: 'nwse-resize',
  se: 'nwse-resize',
  ne: 'nesw-resize',
  sw: 'nesw-resize',
  n: 'ns-resize',
  s: 'ns-resize',
  e: 'ew-resize',
  w: 'ew-resize',
}

function handleStyle(pos: CropHandle): CSSProperties {
  const base: CSSProperties = { cursor: HANDLE_CURSOR[pos] }
  if (pos.includes('n')) base.top = -5
  if (pos.includes('s')) base.bottom = -5
  if (pos.includes('w')) base.left = -5
  if (pos.includes('e')) base.right = -5
  if (pos === 'n' || pos === 's') {
    base.left = '50%'
    base.marginLeft = -5
  }
  if (pos === 'e' || pos === 'w') {
    base.top = '50%'
    base.marginTop = -5
  }
  return base
}

export function CropDialog({
  labels,
  image,
  size,
  onApply,
  onCancel,
  extraFooter,
  lang = 'en',
}: {
  labels: ImageDialogLabels
  /** source picture as a data URL */
  image: string
  /** its size, where known: keeps the preview's room while it loads and when it cannot */
  size?: PictureSize | null
  /** cropped PNG (base64, no data: prefix) plus the kept-region fractions */
  onApply: (png: string, crop: CropFractions) => void
  onCancel: () => void
  /** extra controls between the hint and the action buttons */
  extraFooter?: ReactNode
  /** language of the edge handle names */
  lang?: Lang
}): ReactElement {
  const [loaded, setLoaded] = useState(false)
  const [error, setError] = useState<ErrorKey | null>(null)
  const [crop, setCrop] = useState<CropFractions>({ l: 0, t: 0, r: 1, b: 1 })
  /** preview display size (CSS px) */
  const [view, setView] = useState<{ w: number; h: number } | null>(() =>
    size ? cropView(size) : null,
  )
  const imgRef = useRef<HTMLImageElement | null>(null)
  const sizeRef = useRef(size)
  const dragRef = useRef<{
    handle: CropHandle
    startX: number
    startY: number
    start: CropFractions
  } | null>(null)

  const updateView = useCallback(() => {
    if (sizeRef.current) setView(cropView(sizeRef.current))
  }, [])

  useEffect(() => {
    window.addEventListener('resize', updateView)
    return () => window.removeEventListener('resize', updateView)
  }, [updateView])

  useEffect(() => {
    let cancelled = false
    const img = new Image()
    img.onload = () => {
      if (cancelled) return
      if (!img.naturalWidth || !img.naturalHeight) {
        setError('loadFailed')
        return
      }
      imgRef.current = img
      sizeRef.current = { width: img.naturalWidth, height: img.naturalHeight }
      updateView()
      setLoaded(true)
    }
    img.onerror = () => {
      if (!cancelled) setError('loadFailed')
    }
    img.src = image
    return () => {
      cancelled = true
    }
  }, [image, updateView])

  const apply = useCallback(() => {
    const img = imgRef.current
    if (!img) return
    try {
      onApply(cropImagePng(img, crop), crop)
    } catch {
      setError('processFailed')
    }
  }, [crop, onApply])

  // Esc / Tab / initial focus come from useModalKeys on the backdrop.
  const modalKeys = useModalKeys(onCancel, { restoreFocus: true })
  const applyRef = useApplyFocus(modalKeys.ref, loaded)

  const minSide = useCallback(
    () => ({
      w: view ? MIN_CROP_PX / view.w : 0,
      h: view ? MIN_CROP_PX / view.h : 0,
    }),
    [view],
  )

  const onHandleKeyDown = (e: ReactKeyboardEvent, handle: CropEdge) => {
    const delta = cropEdgeArrowDelta(e.key, handle, e.shiftKey)
    if (!delta) return
    const min = minSide()
    const next = nudgeCropEdge(crop, handle, delta.dx, delta.dy, min.w, min.h)
    if (next.l === crop.l && next.t === crop.t && next.r === crop.r && next.b === crop.b) return
    e.preventDefault()
    e.stopPropagation()
    setError(null)
    setCrop(next)
  }

  const startDrag = (handle: CropHandle) => (e: ReactMouseEvent) => {
    e.preventDefault()
    e.stopPropagation()
    setError(null)
    dragRef.current = { handle, startX: e.clientX, startY: e.clientY, start: crop }
  }

  useEffect(() => {
    if (!view) return
    const minW = MIN_CROP_PX / view.w
    const minH = MIN_CROP_PX / view.h
    const onMove = (e: MouseEvent) => {
      const drag = dragRef.current
      if (!drag) return
      const dx = (e.clientX - drag.startX) / view.w
      const dy = (e.clientY - drag.startY) / view.h
      const s = drag.start
      let { l, t: top, r, b } = s
      if (drag.handle === 'move') {
        const w = s.r - s.l
        const h = s.b - s.t
        l = Math.min(Math.max(0, s.l + dx), 1 - w)
        top = Math.min(Math.max(0, s.t + dy), 1 - h)
        r = l + w
        b = top + h
      } else {
        if (drag.handle.includes('w')) l = Math.min(Math.max(0, s.l + dx), s.r - minW)
        if (drag.handle.includes('e')) r = Math.max(Math.min(1, s.r + dx), s.l + minW)
        if (drag.handle.includes('n')) top = Math.min(Math.max(0, s.t + dy), s.b - minH)
        if (drag.handle.includes('s')) b = Math.max(Math.min(1, s.b + dy), s.t + minH)
      }
      setCrop({ l, t: top, r, b })
    }
    const onUp = () => {
      dragRef.current = null
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
    return () => {
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
    }
  }, [view])

  const px = (v: number, total: number) => Math.round(v * total)

  return (
    <div className="gs-imgdlg-mask" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div
        className="gs-imgdlg gs-imgdlg-crop"
        role="dialog"
        aria-modal="true"
        aria-label={labels.cropTitle}
        onKeyDown={(e) => {
          if (e.key !== 'Enter' || !loaded || error) return
          // a focused edge or button owns Enter: a global Enter must not apply
          // a crop the user did not ask for
          if ((e.target as HTMLElement | null)?.closest?.('button, [role="slider"]')) return
          e.preventDefault()
          apply()
        }}
      >
        <h2 className="gs-imgdlg-title">{labels.cropTitle}</h2>
        <div className="gs-imgdlg-body">
          <Stage
            labels={labels}
            title={labels.cropTitle}
            error={error}
            loaded={loaded}
            style={{ padding: CROP_HANDLE_GUTTER }}
          >
            {!loaded && view && <div style={{ width: view.w, height: view.h }} />}
            {loaded && view && (
              <div className="gs-imgdlg-crop-view" style={{ width: view.w, height: view.h }}>
                <img src={image} width={view.w} height={view.h} draggable={false} alt="" />
                {/* the four dimmed regions outside the crop box */}
                <div
                  className="gs-imgdlg-shade"
                  style={{ left: 0, top: 0, width: '100%', height: px(crop.t, view.h) }}
                />
                <div
                  className="gs-imgdlg-shade"
                  style={{ left: 0, bottom: 0, width: '100%', height: view.h - px(crop.b, view.h) }}
                />
                <div
                  className="gs-imgdlg-shade"
                  style={{
                    left: 0,
                    top: px(crop.t, view.h),
                    width: px(crop.l, view.w),
                    height: px(crop.b, view.h) - px(crop.t, view.h),
                  }}
                />
                <div
                  className="gs-imgdlg-shade"
                  style={{
                    right: 0,
                    top: px(crop.t, view.h),
                    width: view.w - px(crop.r, view.w),
                    height: px(crop.b, view.h) - px(crop.t, view.h),
                  }}
                />
                <div
                  className="gs-imgdlg-crop-box"
                  style={{
                    left: `${crop.l * 100}%`,
                    top: `${crop.t * 100}%`,
                    width: `${(crop.r - crop.l) * 100}%`,
                    height: `${(crop.b - crop.t) * 100}%`,
                  }}
                  onMouseDown={startDrag('move')}
                >
                  {HANDLES.map((pos) => (
                    <div
                      key={pos}
                      className="gs-imgdlg-handle"
                      style={handleStyle(pos)}
                      role="slider"
                      tabIndex={0}
                      aria-label={CROP_EDGE_LABELS[lang][pos]}
                      aria-valuemin={0}
                      aria-valuemax={100}
                      aria-valuenow={Math.round(cropEdgeValue(crop, pos) * 100)}
                      aria-orientation={
                        pos.includes('n') || pos.includes('s') ? 'vertical' : 'horizontal'
                      }
                      data-crop-edge={pos}
                      onMouseDown={startDrag(pos)}
                      onKeyDown={(e) => onHandleKeyDown(e, pos)}
                    />
                  ))}
                </div>
              </div>
            )}
          </Stage>
          <div className="gs-imgdlg-hint">{labels.cropHint}</div>
          {extraFooter}
        </div>
        <div className="gs-imgdlg-actions">
          <button type="button" className="gs-imgdlg-btn" onClick={onCancel}>
            {labels.cancel}
          </button>
          <button
            type="button"
            className="gs-imgdlg-btn primary"
            ref={applyRef}
            onClick={apply}
            disabled={!loaded || !!error}
          >
            {labels.apply}
          </button>
        </div>
      </div>
    </div>
  )
}
