/**
 * Cutout (background removal) dialog — a simplified take on PowerPoint "Remove Background".
 *
 * Entry: select a picture → format pane / "Picture Format" tab / context menu "Remove background".
 * Interaction: tolerance slider (0-100) with live preview, checkerboard background shows
 * transparent areas; on apply, calls back with the background-removed PNG dataUrl (with alpha)
 * and App replaces the original picture.
 *
 * Performance: slider preview computes on a ≤520px downsampled copy to stay smooth; clicking
 * "Apply" recomputes at the original resolution, and representative background colors are always
 * sampled from the original-resolution border.
 */
import { useCallback, useEffect, useId, useRef, useState } from 'react'
import { SUBJECT_TOLERANCE, cutoutGuardOf, rangeAt, type CutoutGuard } from '@genoffice/ui'
import { removeBackground, sampleBackgroundColors, type PixelImage, type RGB } from '../cutout'
import { useI18n, type StringKey } from '../i18n/locale'
import { setImageSource } from '../image-loader'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'

/** Longest side of the preview canvas (px) */
const PREVIEW_MAX = 520
const DEFAULT_TOLERANCE = 30

interface Props {
  /** Original image dataUrl (full source, without crop) */
  dataUrl: string
  /** its size, where known: keeps the preview's room while it loads and when it cannot */
  size?: { width: number; height: number }
  /** Apply: the background-removed PNG dataUrl (with alpha channel) */
  onApply: (pngDataUrl: string) => void
  onCancel: () => void
}

export function CutoutDialog({ dataUrl, size, onApply, onCancel }: Props) {
  const { titleId, dialogProps } = useModalDialog(onCancel)
  const { t } = useI18n()
  const [tolerance, setTolerance] = useState(DEFAULT_TOLERANCE)
  const [loaded, setLoaded] = useState(false)
  const [error, setError] = useState<StringKey | null>(null)
  const errorId = useId()
  const [removedPct, setRemovedPct] = useState(0)
  const [applying, setApplying] = useState(false)
  /** the result takes nearly the whole picture: Apply is refused, or the sentence alone is shown */
  const [guard, setGuard] = useState<CutoutGuard | null>(null)

  const [room] = useState(() => {
    if (!size) return null
    const scale = Math.min(1, PREVIEW_MAX / Math.max(size.width, size.height))
    return {
      width: Math.max(1, Math.round(size.width * scale)),
      height: Math.max(1, Math.round(size.height * scale)),
    }
  })

  const canvasRef = useRef<HTMLCanvasElement>(null)
  const rangeRef = useRef<HTMLInputElement>(null)
  /** Original-resolution pixels (used on apply) */
  const fullRef = useRef<PixelImage | null>(null)
  /** Downsampled pixels (for live slider preview) */
  const previewRef = useRef<PixelImage | null>(null)
  /** Representative background colors (sampled from the original-resolution border; shared by preview/apply for consistency) */
  const bgColorsRef = useRef<RGB[]>([])
  /** judges a result against what the preview shows and what a plain background's tolerance leaves */
  const guardOfRef = useRef<ReturnType<typeof cutoutGuardOf> | null>(null)
  const rafRef = useRef<number | null>(null)

  /** Recompute the preview at the current tolerance and draw it */
  const renderPreview = useCallback((tol: number) => {
    const pv = previewRef.current
    const canvas = canvasRef.current
    if (!pv || !canvas) return
    const result = removeBackground(pv, tol, bgColorsRef.current)
    canvas.getContext('2d')!.putImageData(new ImageData(result.data, pv.width, pv.height), 0, 0)
    setRemovedPct(Math.round((result.removedCount / (pv.width * pv.height)) * 100))
    setGuard(guardOfRef.current?.(result.data) ?? null)
  }, [])

  // Load the original → two pixel sets (original resolution + preview resolution), and draw the first preview frame
  useEffect(() => {
    let cancelled = false
    const img = new Image()
    img.onload = () => {
      if (cancelled) return
      const w = img.naturalWidth
      const h = img.naturalHeight
      if (!w || !h) {
        setError('paneCutoutLoadFail')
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
      renderPreview(DEFAULT_TOLERANCE)
    }
    img.onerror = () => {
      if (!cancelled) setError('paneCutoutLoadFail')
    }
    setImageSource(img, dataUrl)
    return () => {
      cancelled = true
    }
  }, [dataUrl, renderPreview])

  // the slider is disabled while the picture loads, so the dialog opened with Cancel focused
  useEffect(() => {
    if (loaded) rangeRef.current?.focus()
  }, [loaded])

  // Slider change → recompute the preview coalesced by rAF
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

  const canApply = loaded && !error && !applying && guard !== 'block'
  // what went wrong comes first: there is no result to say anything about
  const said = error ? t(error) : guard ? t('paneCutoutAlmostAll') : null
  const refused = !!error || guard === 'block'

  /** Apply: recompute at original resolution → PNG dataUrl with alpha */
  const apply = () => {
    const full = fullRef.current
    if (!full || !canApply) return
    setApplying(true)
    // Let "Processing…" render first, then do the recomputation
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
        setError('paneCutoutApplyFail')
      }
    }, 30)
  }

  return (
    <div className="modal-backdrop">
      <div className="modal dlg cutout-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('paneCutoutTitle')}</h2>
        <div className="dlg-body">
          <div
            className={`cutout-preview${refused ? ' failed' : ''}`}
            role="group"
            aria-labelledby={titleId}
            aria-describedby={said ? errorId : undefined}
          >
            <canvas
              ref={canvasRef}
              {...room}
              hidden={!loaded && !room}
              style={{ visibility: loaded ? undefined : 'hidden' }}
            />
            {!loaded && !error && <span className="cutout-message">{t('paneCutoutLoading')}</span>}
          </div>
          <FieldError
            id={errorId}
            error={said}
            remark={!refused}
            sentences={[
              t('paneCutoutLoadFail'),
              t('paneCutoutApplyFail'),
              t('paneCutoutAlmostAll'),
            ]}
          />
          <label className="cutout-tolerance">
            <span className="dlg-label">{t('paneCutoutTolerance')}</span>
            <input
              ref={rangeRef}
              type="range"
              min={0}
              max={100}
              step={1}
              value={tolerance}
              style={rangeAt(tolerance, 0, 100)}
              disabled={!loaded || applying}
              onChange={(e) => onTolerance(Number(e.target.value))}
              onKeyDown={(e) => {
                if (e.key !== 'Enter') return
                e.preventDefault()
                apply()
              }}
            />
            <span className="cutout-value">{tolerance}</span>
          </label>
          <p className="modal-note">
            {t('paneCutoutHint')}
            {/* no result, no percentage; its room stays */}
            <span style={{ visibility: loaded && !error ? undefined : 'hidden' }}>
              {t('paneCutoutRemoved', { pct: removedPct })}
            </span>
          </p>
        </div>
        <div className="modal-actions">
          <button onClick={onCancel} disabled={applying}>
            {t('paneCancel')}
          </button>
          <button className="primary" onClick={apply} disabled={!canApply}>
            {applying ? t('paneCutoutApplying') : t('paneCutoutApply')}
          </button>
        </div>
      </div>
    </div>
  )
}
