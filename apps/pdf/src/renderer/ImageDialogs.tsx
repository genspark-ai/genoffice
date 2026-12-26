/**
 * Image pixel-edit dialogs (ported from docs' PictureDialogs): remove background
 * (tolerance cutout) + crop. Both return baked PNG pixels — PDF images are bitmaps,
 * so every edit lands as a replaceImage op on the pending-edit pipeline.
 *
 * Remove background: tolerance slider with live preview; the preview computes on a
 * ≤520px downsampled copy, applying recomputes at the source resolution.
 * Crop: drag 8 handles (or drag inside the box to move); applying returns the cropped
 * pixels plus the kept-region fractions so App can shrink the page footprint to match.
 */
import { useCallback, useEffect, useId, useRef, useState } from 'react'
import type { MouseEvent as ReactMouseEvent, ReactElement, ReactNode } from 'react'
import {
  SUBJECT_TOLERANCE,
  cutoutGuardOf,
  dialogTitle,
  fieldLabel,
  rangeAt,
  type CutoutGuard,
} from '@genoffice/ui'
import { removeBackground, sampleBackgroundColors, type PixelImage, type RGB } from './cutout'
import { DEFAULT_CUTOUT_TOLERANCE, type CropFractions } from './image-bake'
import type { StringKey, TFunc } from './i18n/locale'
import { isTopDialog, useModalDialog } from './modal-dialog'

/** Longest side of the preview canvas (px) */
const PREVIEW_MAX = 520
/** Window width and height around the crop preview: dialog margins and padding, title, hint, buttons */
const CROP_CHROME_W = 108
const CROP_CHROME_H = 282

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

interface PictureSize {
  width: number
  height: number
}

/** The size a PNG states in its header: the preview has its room before the picture is decoded */
export function pngSize(b64: string): PictureSize | null {
  try {
    const head = Uint8Array.from(atob(b64.slice(0, 32)), (ch) => ch.charCodeAt(0))
    const view = new DataView(head.buffer)
    if (view.getUint32(0) !== 0x89504e47 || view.getUint32(12) !== 0x49484452) return null
    const width = view.getUint32(16)
    const height = view.getUint32(20)
    return width && height ? { width, height } : null
  } catch {
    return null
  }
}

const cropView = ({ width, height }: PictureSize): { w: number; h: number } =>
  fitPreview(
    width,
    height,
    Math.max(80, Math.min(PREVIEW_MAX, window.innerWidth - CROP_CHROME_W)),
    Math.max(80, Math.min(PREVIEW_MAX, window.innerHeight - CROP_CHROME_H)),
  )

/** A sentence about the result under the preview; one that blocks is shown as what went wrong is */
interface StageNote {
  key: StringKey
  blocks: boolean
}

/** The preview, and under it the room for what went wrong: the dialog has one height in every state */
function PictureStage({
  t,
  title,
  loaded,
  error,
  note,
  children,
}: {
  t: TFunc
  title: string
  loaded: boolean
  error: StringKey | null
  note?: StageNote | null
  children: ReactNode
}) {
  const errorId = useId()
  // what went wrong comes first: there is no result to say anything about
  const said = error ? { key: error, blocks: true } : (note ?? null)
  return (
    <>
      <div
        className={`pdf-picture-stage${said?.blocks ? ' failed' : ''}`}
        role="group"
        aria-label={title}
        aria-describedby={said ? errorId : undefined}
      >
        {children}
        {!loaded && !error && <span className="pdf-picture-loading">{t('imageLoading')}</span>}
      </div>
      <div className="pdf-picture-error-slot">
        {said && (
          <p
            id={errorId}
            className={said.blocks ? 'pdf-picture-error' : 'pdf-picture-note'}
            role={said.blocks ? 'alert' : 'status'}
          >
            {t(said.key)}
          </p>
        )}
      </div>
    </>
  )
}

const toDataUrl = (b64: string): string => `data:image/png;base64,${b64}`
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

/* ================= Remove background ================= */

export function CutoutDialog({
  t,
  image,
  onApply,
  onCancel,
}: {
  t: TFunc
  /** Source pixels (base64 PNG, no data: prefix) */
  image: string
  /** Apply: background-removed PNG (base64) */
  onApply: (png: string) => void
  onCancel: () => void
}): ReactElement {
  const [tolerance, setTolerance] = useState(DEFAULT_CUTOUT_TOLERANCE)
  const [loaded, setLoaded] = useState(false)
  const [error, setError] = useState<StringKey | null>(null)
  const [removedPct, setRemovedPct] = useState(0)
  const [applying, setApplying] = useState(false)
  /** the result takes nearly the whole picture: Apply is refused, or the sentence alone is shown */
  const [guard, setGuard] = useState<CutoutGuard | null>(null)
  // Cancel is off while applying, and so is Escape
  const dialogRef = useModalDialog(onCancel, { escape: !applying })

  const [room] = useState(() => {
    const size = pngSize(image)
    return size && fitPreview(size.width, size.height, PREVIEW_MAX, PREVIEW_MAX)
  })

  const canvasRef = useRef<HTMLCanvasElement>(null)
  const sliderRef = useRef<HTMLInputElement>(null)
  /** Source-resolution pixels (used on apply) */
  const fullRef = useRef<PixelImage | null>(null)
  /** Downsampled pixels (for the slider's live preview) */
  const previewRef = useRef<PixelImage | null>(null)
  /** Background representative colors (sampled once at source resolution, shared by preview/apply) */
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
        setError('imageLoadFail')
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
      if (!cancelled) setError('imageLoadFail')
    }
    img.src = toDataUrl(image)
    return () => {
      cancelled = true
    }
  }, [image, renderPreview])

  // the slider is the first field, but it cannot take the focus until the picture is there
  useEffect(() => {
    if (loaded && document.activeElement?.closest('.modal-actions')) sliderRef.current?.focus()
  }, [loaded])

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

  const apply = () => {
    const full = fullRef.current
    if (!full || applying || guard === 'block') return
    setApplying(true)
    // let the "processing…" state render before the heavy recompute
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
        setError('imageProcessFail')
      }
    }, 30)
  }

  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-cutout-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={dialogTitle(t('imageCutout'))}
      >
        <h2>{dialogTitle(t('imageCutout'))}</h2>
        <div className="dlg-body">
          <PictureStage
            t={t}
            title={dialogTitle(t('imageCutout'))}
            loaded={loaded}
            error={error}
            note={guard && { key: 'imageCutoutAlmostAll', blocks: guard === 'block' }}
          >
            <canvas
              ref={canvasRef}
              width={room?.w}
              height={room?.h}
              hidden={!loaded && !room}
              style={{ visibility: loaded ? undefined : 'hidden' }}
            />
          </PictureStage>
          <label className="pdf-cutout-tolerance">
            <span className="dlg-label">{fieldLabel(t('imageCutoutTolerance'))}</span>
            <input
              ref={sliderRef}
              type="range"
              min={0}
              max={100}
              step={1}
              value={tolerance}
              style={rangeAt(tolerance, 0, 100)}
              disabled={!loaded || applying}
              onChange={(e) => onTolerance(Number(e.target.value))}
            />
            <span className="pdf-cutout-value">{tolerance}</span>
          </label>
          <p className="pdf-dlg-note">
            {t('imageCutoutHint')}
            {/* no result, no percentage; its room stays */}
            <span style={{ visibility: loaded && !error ? undefined : 'hidden' }}>
              {t('imageCutoutRemoved', { pct: removedPct })}
            </span>
          </p>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onCancel} disabled={applying}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="btn-primary"
            onClick={apply}
            disabled={!loaded || !!error || applying || guard === 'block'}
          >
            {applying ? t('imageProcessing') : t('imageApply')}
          </button>
        </div>
      </div>
    </div>
  )
}

/* ================= Crop ================= */

type CropHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w' | 'move'

/** Minimum crop-box side (preview px), prevents dragging to 0 */
const MIN_CROP_PX = 16

export function CropDialog({
  t,
  image,
  onApply,
  onCancel,
  title,
  extraFooter,
}: {
  t: TFunc
  /** Source pixels (base64 PNG, no data: prefix) */
  image: string
  /** Apply: cropped PNG (base64) + kept-region fractions (for the footprint shrink) */
  onApply: (png: string, crop: CropFractions) => void
  onCancel: () => void
  /** Dialog title; defaults to the image-crop label */
  title?: string
  /** Extra controls rendered between the hint and the action buttons (e.g. a scope checkbox) */
  extraFooter?: ReactNode
}): ReactElement {
  const [loaded, setLoaded] = useState(false)
  const [error, setError] = useState<StringKey | null>(null)
  const [crop, setCrop] = useState<CropFractions>({ l: 0, t: 0, r: 1, b: 1 })
  /** Preview display size (CSS px) */
  const [view, setView] = useState<{ w: number; h: number } | null>(() => {
    const size = pngSize(image)
    return size && cropView(size)
  })
  const imgRef = useRef<HTMLImageElement | null>(null)
  const dragRef = useRef<{
    handle: CropHandle
    startX: number
    startY: number
    start: CropFractions
  } | null>(null)
  const applyRef = useRef<HTMLButtonElement>(null)
  const dialogRef = useModalDialog(onCancel)

  const updateView = useCallback(() => {
    const img = imgRef.current
    const size = img ? { width: img.naturalWidth, height: img.naturalHeight } : pngSize(image)
    if (size) setView(cropView(size))
  }, [image])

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
        setError('imageLoadFail')
        return
      }
      imgRef.current = img
      updateView()
      setLoaded(true)
    }
    img.onerror = () => {
      if (!cancelled) setError('imageLoadFail')
    }
    img.src = toDataUrl(image)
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
      setError('imageProcessFail')
    }
  }, [crop, onApply])

  // Apply cannot take the focus until the picture is there; a control reached by then keeps it
  const openFocus = useRef<Element | null>(null)
  useEffect(() => {
    openFocus.current = document.activeElement
  }, [])
  useEffect(() => {
    if (loaded && document.activeElement === openFocus.current) applyRef.current?.focus()
  }, [loaded])

  // Enter applies from anywhere but a button, which it presses. The dialog has already answered
  // an Enter in the checkbox: that one arrives here prevented.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Enter' || e.defaultPrevented || !loaded || error) return
      if (!isTopDialog(dialogRef.current) || (e.target as Element).closest?.('button')) return
      e.preventDefault()
      apply()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [apply, loaded, error, dialogRef])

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

  const HANDLES: CropHandle[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']
  const heading = dialogTitle(title ?? t('imageCrop'))
  const px = (v: number, total: number) => Math.round(v * total)

  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-crop-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={heading}
      >
        <h2>{heading}</h2>
        <div className="dlg-body">
          <PictureStage t={t} title={heading} loaded={loaded} error={error}>
            {!loaded && view && <div style={{ width: view.w, height: view.h }} />}
            {loaded && view && (
              <div className="pdf-crop-view" style={{ width: view.w, height: view.h }}>
                <img
                  src={toDataUrl(image)}
                  width={view.w}
                  height={view.h}
                  draggable={false}
                  alt=""
                />
                {/* the four masks outside the crop box */}
                <div
                  className="pdf-crop-shade"
                  style={{ left: 0, top: 0, width: '100%', height: px(crop.t, view.h) }}
                />
                <div
                  className="pdf-crop-shade"
                  style={{
                    left: 0,
                    bottom: 0,
                    width: '100%',
                    height: view.h - px(crop.b, view.h),
                  }}
                />
                <div
                  className="pdf-crop-shade"
                  style={{
                    left: 0,
                    top: px(crop.t, view.h),
                    width: px(crop.l, view.w),
                    height: px(crop.b, view.h) - px(crop.t, view.h),
                  }}
                />
                <div
                  className="pdf-crop-shade"
                  style={{
                    right: 0,
                    top: px(crop.t, view.h),
                    width: view.w - px(crop.r, view.w),
                    height: px(crop.b, view.h) - px(crop.t, view.h),
                  }}
                />
                <div
                  className="pdf-crop-box"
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
                      className="pdf-crop-handle"
                      data-handle={pos}
                      onMouseDown={startDrag(pos)}
                    />
                  ))}
                </div>
              </div>
            )}
          </PictureStage>
          <p className="pdf-dlg-note">{t('imageCropHint')}</p>
          {extraFooter && <div className="dlg-check-list">{extraFooter}</div>}
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            ref={applyRef}
            type="button"
            className="btn-primary"
            onClick={apply}
            disabled={!loaded || !!error}
          >
            {t('imageApply')}
          </button>
        </div>
      </div>
    </div>
  )
}
