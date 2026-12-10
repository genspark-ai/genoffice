import { useRef, useState } from 'react'
import type { PointerEvent as ReactPointerEvent } from 'react'
import { pdfRectToCss, viewToPdf } from './annotations'
import type { PageGeom } from './annotations'

type Rect = [number, number, number, number]

/** a smaller drag is a click, not a region (PDF points) */
export const AI_REGION_MIN_PTS = 6

/**
 * "Select region for AI" (genspark-ai/genoffice#3161): while active, a drag on
 * the page draws a rectangle that becomes the AI scope. Shows the live drag and
 * the region currently in scope. Coordinates are PDF user space, like the
 * redaction layer this mirrors.
 */
export function AiRegionLayer({
  active,
  geom,
  scale,
  pageWidth,
  pageHeight,
  region,
  label,
  onCommit,
}: {
  active: boolean
  geom: PageGeom
  scale: number
  pageWidth: number
  pageHeight: number
  /** the region in scope on this page, if any */
  region: readonly [number, number, number, number] | null
  label: string
  onCommit: (rect: Rect) => void
}) {
  const [live, setLive] = useState<Rect | null>(null)
  const start = useRef<[number, number] | null>(null)
  const toPdf = (e: ReactPointerEvent): [number, number] => {
    const box = e.currentTarget.getBoundingClientRect()
    return viewToPdf(geom, (e.clientX - box.left) / scale, (e.clientY - box.top) / scale)
  }
  const rectTo = (e: ReactPointerEvent, [sx, sy]: [number, number]): Rect => {
    const [x, y] = toPdf(e)
    return [Math.min(sx, x), Math.min(sy, y), Math.max(sx, x), Math.max(sy, y)]
  }
  const down = (e: ReactPointerEvent) => {
    if (!active || e.button !== 0) return
    // no text selection, no hand pan: the drag is the region
    e.preventDefault()
    e.stopPropagation()
    e.currentTarget.setPointerCapture(e.pointerId)
    start.current = toPdf(e)
  }
  const move = (e: ReactPointerEvent) => {
    if (!active || !start.current) return
    setLive(rectTo(e, start.current))
  }
  const up = (e: ReactPointerEvent) => {
    const rect = start.current && e.type === 'pointerup' ? rectTo(e, start.current) : live
    start.current = null
    setLive(null)
    if (!rect) return
    if (rect[2] - rect[0] < AI_REGION_MIN_PTS || rect[3] - rect[1] < AI_REGION_MIN_PTS) return
    onCommit(rect)
  }
  const cancel = () => {
    start.current = null
    setLive(null)
  }
  const shown = live ?? region
  return (
    <div
      className={`pdf-ai-region-layer${active ? ' active' : ''}`}
      style={{
        width: pageWidth * scale,
        height: pageHeight * scale,
        pointerEvents: active ? 'auto' : 'none',
      }}
      onPointerDown={down}
      onPointerMove={move}
      onPointerUp={up}
      onPointerCancel={cancel}
    >
      {shown && (
        <div
          className="pdf-ai-region-mark"
          style={pdfRectToCss(geom, shown, scale)}
          aria-label={label}
        />
      )}
    </div>
  )
}
