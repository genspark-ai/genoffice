/**
 * Picture Format dialogs: remove background (tolerance cutout) + crop.
 *
 * Remove background: same interaction as slides' CutoutDialog — a tolerance slider with live
 * preview; the preview computes on a ≤520px downsampled copy, applying recomputes at the
 * original resolution and returns a transparent PNG dataUrl.
 *
 * Crop: drag 8 handles on the preview (or drag inside the box to move) to pick the kept
 * region; applying bakes the selection into a new dataUrl at the original resolution
 * (png keeps transparency, jpeg stays jpeg). Reuses the .modal-backdrop/.modal styles.
 */
import React, { useCallback, useEffect, useId, useRef, useState } from 'react'
import { SUBJECT_TOLERANCE, cutoutGuardOf, rangeAt, type CutoutGuard } from '@genoffice/ui'
import { removeBackground, sampleBackgroundColors, type PixelImage, type RGB } from '../cutout'
import { cropWindowBox, type CropWindow } from '../editor/auto-crop'
import { useI18n, type StringKey } from '../i18n/locale'
import { useModalKeys } from './modal-keys'

/** Longest side of the preview canvas (px) */
const PREVIEW_MAX = 520
const DEFAULT_TOLERANCE = 30
const CROP_HANDLE_GUTTER = 6

export function fitCropPreview(
  naturalWidth: number,
  naturalHeight: number,
  maxWidth = PREVIEW_MAX,
  maxHeight = PREVIEW_MAX,
): { w: number; h: number } {
  const scale = Math.min(1, maxWidth / naturalWidth, maxHeight / naturalHeight)
  return {
    w: Math.max(1, Math.round(naturalWidth * scale)),
    h: Math.max(1, Math.round(naturalHeight * scale)),
  }
}

/** Checkerboard backdrop: visualizes transparent areas */
const CHECKERBOARD: React.CSSProperties = {
  background: 'repeating-conic-gradient(#d5d5d5 0% 25%, #ffffff 0% 50%) 0 0 / 16px 16px',
}

interface PictureSize {
  width: number
  height: number
}

/**
 * The size of a picture the page already shows, so that the preview has its room while the dialog
 * decodes it again, and keeps it when that fails.
 */
function shownPictureSize(dataUrl: string): PictureSize | null {
  const img = [...document.images].find(
    (one) => one.naturalWidth > 0 && one.naturalHeight > 0 && one.getAttribute('src') === dataUrl,
  )
  return img ? { width: img.naturalWidth, height: img.naturalHeight } : null
}

const cropView = ({ width, height }: PictureSize): { w: number; h: number } =>
  fitCropPreview(
    width,
    height,
    Math.max(80, Math.min(PREVIEW_MAX, window.innerWidth - 92)),
    Math.max(80, Math.min(PREVIEW_MAX, window.innerHeight - 260)),
  )

/** A sentence about the result under the preview; one that blocks is shown as what went wrong is. */
interface StageNote {
  key: StringKey
  blocks: boolean
}

/** The preview, and under it the room for what went wrong: the dialog has one height in every state. */
function PictureStage({
  titleId,
  loaded,
  error,
  note,
  children,
}: {
  titleId: string
  loaded: boolean
  error: StringKey | null
  note?: StageNote | null
  children: React.ReactNode
}) {
  const { t } = useI18n()
  const errorId = useId()
  // what went wrong comes first: there is no result to say anything about
  const said = error ? { key: error, blocks: true } : (note ?? null)
  return (
    <>
      <div
        className={`picture-stage${said?.blocks ? ' failed' : ''}`}
        style={CHECKERBOARD}
        role="group"
        aria-labelledby={titleId}
        aria-describedby={said ? errorId : undefined}
      >
        {children}
        {!loaded && !error && <span className="picture-loading">{t('ribbonLoading')}</span>}
      </div>
      <div className="picture-error-slot">
        {said && (
          <p
            id={errorId}
            className={said.blocks ? 'picture-error' : 'picture-note'}
            role={said.blocks ? 'alert' : 'status'}
          >
            {t(said.key)}
          </p>
        )}
      </div>
    </>
  )
}

/* ================= Remove background ================= */

interface CutoutProps {
  dataUrl: string
  /** the part of the picture its file shows: the rest is left out of the result */
  shown?: CropWindow | null
  /** Apply: the background-removed PNG dataUrl (with alpha channel) */
  onApply: (pngDataUrl: string) => void
  onCancel: () => void
}

/**
 * While the picture loads the dialog itself has the focus, so an early Enter does not press Cancel;
 * then the control it starts on takes it.
 */
function useStartFocus<T extends HTMLElement>(loaded: boolean) {
  const dialog = useRef<HTMLDivElement>(null)
  const start = useRef<T>(null)
  useEffect(() => dialog.current?.focus(), [])
  useEffect(() => {
    if (loaded && document.activeElement === dialog.current) start.current?.focus()
  }, [loaded])
  return { dialog, start }
}

export function CutoutDialog({ dataUrl, shown, onApply, onCancel }: CutoutProps) {
  const { t } = useI18n()
  const [tolerance, setTolerance] = useState(DEFAULT_TOLERANCE)
  const [loaded, setLoaded] = useState(false)
  const [error, setError] = useState<StringKey | null>(null)
  const [removedPct, setRemovedPct] = useState(0)
  const [applying, setApplying] = useState(false)
  /** the result takes nearly the whole picture: Apply is refused, or the sentence alone is shown */
  const [guard, setGuard] = useState<CutoutGuard | null>(null)

  const [room] = useState(() => {
    const size = shownPictureSize(dataUrl)
    const part = size && ((shown && cropWindowBox(shown, size.width, size.height)) || null)
    return size && fitCropPreview(part?.w ?? size.width, part?.h ?? size.height)
  })

  const canvasRef = useRef<HTMLCanvasElement>(null)
  /** Original-resolution pixels (used on apply) */
  const fullRef = useRef<PixelImage | null>(null)
  /** Downsampled pixels (for the slider's live preview) */
  const previewRef = useRef<PixelImage | null>(null)
  /** Background representative colors (from original-resolution border sampling, shared by preview/apply for consistency) */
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
      if (!img.naturalWidth || !img.naturalHeight) {
        setError('ribbonImageLoadFail')
        return
      }
      const part = (shown && cropWindowBox(shown, img.naturalWidth, img.naturalHeight)) || {
        x: 0,
        y: 0,
        w: img.naturalWidth,
        h: img.naturalHeight,
      }
      const { w, h } = part
      const grab = (dw: number, dh: number): PixelImage => {
        const c = document.createElement('canvas')
        c.width = dw
        c.height = dh
        const ctx = c.getContext('2d')!
        ctx.drawImage(img, part.x, part.y, w, h, 0, 0, dw, dh)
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
      renderPreview(DEFAULT_TOLERANCE)
    }
    img.onerror = () => {
      if (!cancelled) setError('ribbonImageLoadFail')
    }
    img.src = dataUrl
    return () => {
      cancelled = true
    }
  }, [dataUrl, shown, renderPreview])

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

  const focus = useStartFocus<HTMLInputElement>(loaded)
  // Esc/Tab handled by useModalKeys on the backdrop (single handler).
  const modalKeys = useModalKeys(onCancel)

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
        onApply(c.toDataURL('image/png'))
      } catch {
        setApplying(false)
        setError('ribbonImageProcessFail')
      }
    }, 30)
  }

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div
        ref={focus.dialog}
        tabIndex={-1}
        className="modal pg-dlg cutout-modal"
        role="dialog"
        aria-modal="true"
        aria-labelledby="cutout-title"
        style={{ maxWidth: PREVIEW_MAX + 48, outline: 'none' }}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id="cutout-title">{t('ribbonRemoveBg')}</h2>
        <div className="dlg-body">
          <PictureStage
            titleId="cutout-title"
            loaded={loaded}
            error={error}
            note={guard && { key: 'ribbonCutoutAlmostAll', blocks: guard === 'block' }}
          >
            <canvas
              ref={canvasRef}
              width={room?.w}
              height={room?.h}
              style={{
                display: loaded || room ? 'block' : 'none',
                visibility: loaded ? undefined : 'hidden',
              }}
            />
          </PictureStage>
          <label className="picture-tolerance">
            <span style={{ whiteSpace: 'nowrap' }}>{t('ribbonCutoutTolerance')}</span>
            <input
              ref={focus.start}
              type="range"
              min={0}
              max={100}
              step={1}
              value={tolerance}
              disabled={!loaded || applying}
              onChange={(e) => onTolerance(Number(e.target.value))}
              style={{ flex: 1, ...rangeAt(tolerance, 0, 100) }}
            />
            <span style={{ width: 32, textAlign: 'right' }}>{tolerance}</span>
          </label>
          <div className="picture-hint">
            {t('ribbonCutoutHint')}
            {/* no result, no percentage; its room stays */}
            <span style={{ visibility: loaded && !error ? undefined : 'hidden' }}>
              {t('ribbonCutoutRemoved', { pct: removedPct })}
            </span>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onCancel} disabled={applying}>
            {t('ribbonCancel')}
          </button>
          <button
            className="primary"
            onClick={apply}
            disabled={!loaded || !!error || applying || guard === 'block'}
          >
            {applying ? t('ribbonProcessing') : t('ribbonApply')}
          </button>
        </div>
      </div>
    </div>
  )
}

/* ================= Crop ================= */

/** Crop region (0..1 ratios, relative to the whole image) */
export interface CropRect {
  l: number
  t: number
  r: number
  b: number
}

type CropHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w' | 'move'

/** Minimum crop-box side (preview px), prevents dragging to 0 */
const MIN_CROP_PX = 16

interface CropProps {
  dataUrl: string
  /** the part of the picture its file shows: the crop box starts on it */
  shown?: CropWindow | null
  /** Apply: the cropped dataUrl (png/jpeg follows the original format) */
  onApply: (croppedDataUrl: string) => void
  onCancel: () => void
}

/** The crop box a picture's dialog opens with: what its file shows of it, the whole picture otherwise. */
export function initialCropRect(shown?: CropWindow | null): CropRect {
  const inside = shown && [shown.l, shown.t, shown.r, shown.b].every((share) => share >= 0)
  if (!inside || shown.l + shown.r >= 1 || shown.t + shown.b >= 1) return { l: 0, t: 0, r: 1, b: 1 }
  return { l: shown.l, t: shown.t, r: 1 - shown.r, b: 1 - shown.b }
}

export function CropDialog({ dataUrl, shown, onApply, onCancel }: CropProps) {
  const { t } = useI18n()
  const [loaded, setLoaded] = useState(false)
  const [error, setError] = useState<StringKey | null>(null)
  const [crop, setCrop] = useState<CropRect>(() => initialCropRect(shown))
  /** Preview display size (CSS px) */
  const [view, setView] = useState<{ w: number; h: number } | null>(() => {
    const size = shownPictureSize(dataUrl)
    return size && cropView(size)
  })
  const imgRef = useRef<HTMLImageElement | null>(null)
  const boxRef = useRef<HTMLDivElement>(null)
  const dragRef = useRef<{
    handle: CropHandle
    startX: number
    startY: number
    start: CropRect
  } | null>(null)

  const updateView = useCallback(() => {
    const img = imgRef.current
    const size = img
      ? { width: img.naturalWidth, height: img.naturalHeight }
      : shownPictureSize(dataUrl)
    if (size) setView(cropView(size))
  }, [dataUrl])

  useEffect(() => {
    document.body.classList.add('docs-crop-active')
    return () => document.body.classList.remove('docs-crop-active')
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
        setError('ribbonImageLoadFail')
        return
      }
      imgRef.current = img
      updateView()
      setLoaded(true)
    }
    img.onerror = () => {
      if (!cancelled) setError('ribbonImageLoadFail')
    }
    img.src = dataUrl
    return () => {
      cancelled = true
    }
  }, [dataUrl, updateView])

  const apply = useCallback(() => {
    const img = imgRef.current
    if (!img) return
    const w = img.naturalWidth
    const h = img.naturalHeight
    const sx = Math.round(crop.l * w)
    const sy = Math.round(crop.t * h)
    const sw = Math.max(1, Math.round((crop.r - crop.l) * w))
    const sh = Math.max(1, Math.round((crop.b - crop.t) * h))
    try {
      const c = document.createElement('canvas')
      c.width = sw
      c.height = sh
      c.getContext('2d')!.drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh)
      // jpeg has no alpha channel; keep jpeg to avoid size bloat. Others (png/gif) all output png to preserve transparency
      const isJpeg = /^data:image\/jpeg/.test(dataUrl)
      onApply(isJpeg ? c.toDataURL('image/jpeg', 0.92) : c.toDataURL('image/png'))
    } catch {
      setError('ribbonImageProcessFail')
    }
  }, [crop, dataUrl, onApply])

  // Enter applies, except on a button, which it presses (Esc/Tab come from useModalKeys).
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.target instanceof HTMLButtonElement) return
      if (e.key === 'Enter' && loaded && !error) {
        e.preventDefault()
        apply()
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [apply, loaded, error])

  const focus = useStartFocus<HTMLButtonElement>(loaded)
  const modalKeys = useModalKeys(onCancel)

  const startDrag = (handle: CropHandle) => (e: React.MouseEvent) => {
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
      let { l, t, r, b } = s
      if (drag.handle === 'move') {
        const w = s.r - s.l
        const h = s.b - s.t
        l = Math.min(Math.max(0, s.l + dx), 1 - w)
        t = Math.min(Math.max(0, s.t + dy), 1 - h)
        r = l + w
        b = t + h
      } else {
        if (drag.handle.includes('w')) l = Math.min(Math.max(0, s.l + dx), s.r - minW)
        if (drag.handle.includes('e')) r = Math.max(Math.min(1, s.r + dx), s.l + minW)
        if (drag.handle.includes('n')) t = Math.min(Math.max(0, s.t + dy), s.b - minH)
        if (drag.handle.includes('s')) b = Math.max(Math.min(1, s.b + dy), s.t + minH)
      }
      setCrop({ l, t, r, b })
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

  /** Shared handle style */
  const handleStyle = (pos: CropHandle): React.CSSProperties => {
    const base: React.CSSProperties = {
      position: 'absolute',
      width: 10,
      height: 10,
      background: '#fff',
      border: '1.5px solid #2b5797',
      borderRadius: 2,
      boxSizing: 'border-box',
      zIndex: 2,
    }
    const cursors: Record<string, string> = {
      nw: 'nwse-resize',
      se: 'nwse-resize',
      ne: 'nesw-resize',
      sw: 'nesw-resize',
      n: 'ns-resize',
      s: 'ns-resize',
      e: 'ew-resize',
      w: 'ew-resize',
    }
    base.cursor = cursors[pos]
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

  const HANDLES: CropHandle[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div
        ref={focus.dialog}
        tabIndex={-1}
        className="modal crop-modal pg-dlg"
        role="dialog"
        aria-modal="true"
        aria-labelledby="crop-title"
        style={{
          width: PREVIEW_MAX + 48 + CROP_HANDLE_GUTTER * 2,
          maxWidth: 'calc(100vw - 32px)',
          maxHeight: 'calc(100vh - 32px)',
          boxSizing: 'border-box',
          overflowY: 'auto',
          outline: 'none',
        }}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id="crop-title">{t('ribbonCrop')}</h2>
        <div className="dlg-body">
          <PictureStage titleId="crop-title" loaded={loaded} error={error}>
            {!loaded && view && <div style={{ width: view.w, height: view.h }} />}
            {loaded && view && (
              <div
                ref={boxRef}
                style={{ position: 'relative', width: view.w, height: view.h, userSelect: 'none' }}
              >
                <img
                  src={dataUrl}
                  width={view.w}
                  height={view.h}
                  draggable={false}
                  style={{ display: 'block' }}
                />
                {/* the four masks outside the crop box */}
                {(() => {
                  const px = (v: number, total: number) => Math.round(v * total)
                  const dim: React.CSSProperties = {
                    position: 'absolute',
                    background: 'rgba(0,0,0,0.45)',
                  }
                  return (
                    <>
                      <div
                        style={{
                          ...dim,
                          left: 0,
                          top: 0,
                          width: '100%',
                          height: px(crop.t, view.h),
                        }}
                      />
                      <div
                        style={{
                          ...dim,
                          left: 0,
                          bottom: 0,
                          width: '100%',
                          height: view.h - px(crop.b, view.h),
                        }}
                      />
                      <div
                        style={{
                          ...dim,
                          left: 0,
                          top: px(crop.t, view.h),
                          width: px(crop.l, view.w),
                          height: px(crop.b, view.h) - px(crop.t, view.h),
                        }}
                      />
                      <div
                        style={{
                          ...dim,
                          right: 0,
                          top: px(crop.t, view.h),
                          width: view.w - px(crop.r, view.w),
                          height: px(crop.b, view.h) - px(crop.t, view.h),
                        }}
                      />
                    </>
                  )
                })()}
                {/* crop box + handles */}
                <div
                  style={{
                    position: 'absolute',
                    left: `${crop.l * 100}%`,
                    top: `${crop.t * 100}%`,
                    width: `${(crop.r - crop.l) * 100}%`,
                    height: `${(crop.b - crop.t) * 100}%`,
                    border: '1.5px solid #2b5797',
                    boxSizing: 'border-box',
                    cursor: 'move',
                  }}
                  onMouseDown={startDrag('move')}
                >
                  {HANDLES.map((pos) => (
                    <div key={pos} style={handleStyle(pos)} onMouseDown={startDrag(pos)} />
                  ))}
                </div>
              </div>
            )}
          </PictureStage>
          <div className="picture-hint">{t('ribbonCropHint')}</div>
        </div>
        <div className="modal-actions">
          <button onClick={onCancel}>{t('ribbonCancel')}</button>
          <button
            ref={focus.start}
            className="primary"
            onClick={apply}
            disabled={!loaded || !!error}
          >
            {t('ribbonApply')}
          </button>
        </div>
      </div>
    </div>
  )
}
