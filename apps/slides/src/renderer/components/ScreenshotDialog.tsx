/**
 * Insert › Screenshot: pick a window to insert whole, or a screen to clip a
 * part of. The picker follows the one in Sheets; the capture is shared
 * main-process code.
 */
import { useEffect, useId, useRef, useState } from 'react'
import type { ScreenSourceInfo } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'

export interface Screenshot {
  base64: string
  width: number
  height: number
}

type LoadState =
  { phase: 'loading' } | { phase: 'denied' } | { phase: 'ready'; sources: ScreenSourceInfo[] }

interface ClipRect {
  x: number
  y: number
  w: number
  h: number
}

/** The part of the capture under a rectangle drawn on its on-screen picture. */
export function clipPixels(
  rect: ClipRect,
  shown: { width: number; height: number },
  shot: { width: number; height: number },
): ClipRect {
  const kx = shot.width / shown.width
  const ky = shot.height / shown.height
  const x = Math.max(0, Math.round(rect.x * kx))
  const y = Math.max(0, Math.round(rect.y * ky))
  return {
    x,
    y,
    w: Math.max(1, Math.min(shot.width - x, Math.round(rect.w * kx))),
    h: Math.max(1, Math.min(shot.height - y, Math.round(rect.h * ky))),
  }
}

async function cropShot(shot: Screenshot, area: ClipRect): Promise<Screenshot> {
  const image = new Image()
  image.src = `data:image/png;base64,${shot.base64}`
  await image.decode()
  const canvas = document.createElement('canvas')
  canvas.width = area.w
  canvas.height = area.h
  canvas.getContext('2d')!.drawImage(image, area.x, area.y, area.w, area.h, 0, 0, area.w, area.h)
  return {
    base64: canvas.toDataURL('image/png').split(',')[1]!,
    width: area.w,
    height: area.h,
  }
}

export function ScreenshotDialog({
  onInsert,
  onClose,
}: {
  onInsert: (shot: Screenshot) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const { titleId, dialogProps } = useModalDialog(onClose)
  const [state, setState] = useState<LoadState>({ phase: 'loading' })
  const [tick, setTick] = useState(0)
  const [capturing, setCapturing] = useState<string | null>(null)
  /** the source that could not be captured; '' when the list itself could not be read */
  const [failed, setFailed] = useState<string | null>(null)
  const errorId = useId()
  /** Screen Clipping: the screen as captured, waiting for the part to keep */
  const [clip, setClip] = useState<Screenshot | null>(null)
  const [rect, setRect] = useState<ClipRect | null>(null)
  const dragRef = useRef<{ x: number; y: number } | null>(null)
  const imgRef = useRef<HTMLImageElement>(null)

  useEffect(() => {
    let stale = false
    window.slidesApi
      .screenSources()
      .then((result) => {
        if (stale) return
        setState(
          result.status === 'denied'
            ? { phase: 'denied' }
            : { phase: 'ready', sources: result.sources },
        )
      })
      .catch(() => {
        if (stale) return
        setFailed('')
        setState({ phase: 'ready', sources: [] })
      })
    return () => {
      stale = true
    }
  }, [tick])

  const listed = state.phase === 'ready' && state.sources.some((s) => s.id === failed)
  useEffect(() => {
    if (failed !== null) document.getElementById(errorId)?.scrollIntoView?.({ block: 'nearest' })
  }, [failed, listed, errorId])

  const capture = (source: ScreenSourceInfo) => {
    if (capturing !== null) return
    setCapturing(source.id)
    setFailed(null)
    const clipping = source.kind === 'screen'
    window.slidesApi
      .captureScreenSource({ id: source.id, hideWindow: clipping })
      .then((shot) => {
        setCapturing(null)
        if (!shot) {
          // the list is read again under the message: the window may be gone
          setFailed(source.id)
          setTick((n) => n + 1)
        } else if (clipping) {
          setRect(null)
          setClip(shot)
        } else {
          onInsert(shot)
          onClose()
        }
      })
      .catch(() => {
        setCapturing(null)
        setFailed(source.id)
      })
  }

  const pointIn = (e: React.PointerEvent) => {
    const box = imgRef.current!.getBoundingClientRect()
    return {
      x: Math.max(0, Math.min(box.width, e.clientX - box.left)),
      y: Math.max(0, Math.min(box.height, e.clientY - box.top)),
    }
  }

  // no rectangle drawn: the whole screen goes in
  const insertClip = async () => {
    if (!clip || !imgRef.current) return
    const shown = imgRef.current.getBoundingClientRect()
    const shot = rect ? await cropShot(clip, clipPixels(rect, shown, clip)) : clip
    onInsert(shot)
    onClose()
  }

  const section = (label: string, kind: ScreenSourceInfo['kind']) => {
    const sources = state.phase === 'ready' ? state.sources.filter((s) => s.kind === kind) : []
    if (!sources.length) return null
    return (
      <section className="dlg-group">
        <h3>{label}</h3>
        <div className="screenshot-grid" data-kind={kind}>
          {sources.map((source) => (
            <div key={source.id} className="screenshot-source">
              <button
                type="button"
                disabled={capturing !== null}
                className={
                  capturing === source.id ? 'capturing' : failed === source.id ? 'failed' : ''
                }
                aria-describedby={failed === source.id ? errorId : undefined}
                data-tip={source.name}
                onClick={() => capture(source)}
              >
                {source.thumbnail !== '' && <img src={source.thumbnail} alt="" draggable={false} />}
                <span>{source.name}</span>
              </button>
              {failed === source.id && (
                <p id={errorId} className="dlg-error" role="alert">
                  {t('ribbonScreenshotFailed')}
                </p>
              )}
            </div>
          ))}
        </div>
      </section>
    )
  }

  return (
    <div className="modal-backdrop">
      <div className="modal dlg ins screenshot-dlg" {...dialogProps}>
        <h2 id={titleId}>{t(clip ? 'ribbonScreenClipping' : 'ribbonScreenshot')}</h2>
        <div className="dlg-body">
          {clip ? (
            <>
              <p className="ins-note">{t('ribbonScreenClippingHint')}</p>
              <div
                className="screenshot-clip"
                onPointerDown={(e) => {
                  if (e.button !== 0) return
                  e.currentTarget.setPointerCapture(e.pointerId)
                  dragRef.current = pointIn(e)
                  setRect(null)
                }}
                onPointerMove={(e) => {
                  const from = dragRef.current
                  if (!from) return
                  const to = pointIn(e)
                  setRect({
                    x: Math.min(from.x, to.x),
                    y: Math.min(from.y, to.y),
                    w: Math.abs(to.x - from.x),
                    h: Math.abs(to.y - from.y),
                  })
                }}
                onPointerUp={() => {
                  dragRef.current = null
                  setRect((r) => (r && r.w >= 4 && r.h >= 4 ? r : null))
                }}
              >
                <img
                  ref={imgRef}
                  src={`data:image/png;base64,${clip.base64}`}
                  alt=""
                  draggable={false}
                />
                {rect && (
                  <div
                    className="screenshot-clip-rect"
                    data-testid="screenshot-clip-rect"
                    style={{ left: rect.x, top: rect.y, width: rect.w, height: rect.h }}
                  />
                )}
              </div>
            </>
          ) : (
            <>
              {state.phase === 'loading' && <p className="ins-note">{t('paneCutoutLoading')}</p>}
              {state.phase === 'denied' && (
                <p className="ins-note">{t('ribbonScreenshotDenied')}</p>
              )}
              {section(t('ribbonScreenshotWindows'), 'window')}
              {section(t('ribbonScreenClipping'), 'screen')}
              {state.phase === 'ready' && state.sources.length === 0 && failed === null && (
                <p className="ins-note">{t('ribbonScreenshotEmpty')}</p>
              )}
            </>
          )}
          {/* the list could not be read, or the window is gone from it: under the list */}
          {!clip && (
            <FieldError
              id={errorId}
              error={failed !== null && !listed ? t('ribbonScreenshotFailed') : null}
              sentences={[t('ribbonScreenshotFailed')]}
            />
          )}
        </div>
        <div className="modal-actions">
          {clip ? (
            <button onClick={() => setClip(null)}>{t('ribbonScreenshotBack')}</button>
          ) : (
            <button
              disabled={state.phase === 'loading' || capturing !== null}
              onClick={() => {
                setState({ phase: 'loading' })
                setFailed(null)
                setTick((n) => n + 1)
              }}
            >
              {t('ribbonScreenshotRefresh')}
            </button>
          )}
          <span className="dlg-actions-gap" />
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          {clip && (
            <button className="primary" onClick={() => void insertClip()}>
              {t('ribbonInsert')}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
