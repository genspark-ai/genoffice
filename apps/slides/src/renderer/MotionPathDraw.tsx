/**
 * Drawing a motion path of one's own on the slide (Path Animation > Custom): a line is
 * dragged, a freeform is clicked corner by corner (or dragged freehand), a curve is
 * clicked point by point, a scribble is traced until the button is let go. A double-click
 * or Enter ends a freeform or a curve; the stage's own double-click (edit text) never sees it.
 */
import { useEffect, useRef, useState } from 'react'
import { Group, Path, Rect } from 'react-konva'
import type Konva from 'konva'
import { CANVAS_COLORS } from './canvas-colors'
import { toSvgPath, type PathCmd } from './edit-points'
import { inTextField } from './keyboard-actions'
import { drawnMotionPath, type PathDrawKind } from './motion-path-edit'

type Pt = { x: number; y: number }

export function MotionPathDraw({
  kind,
  slideW,
  slideH,
  zoom,
  chromeScale,
  onDone,
  onCancel,
}: {
  kind: PathDrawKind
  slideW: number
  slideH: number
  zoom: number
  chromeScale: number
  /** the drawn path in slide px */
  onDone: (cmds: PathCmd[]) => void
  onCancel: () => void
}) {
  const k = chromeScale / Math.max(zoom, 0.1)
  const grain = 3 * k
  const pts = useRef<Pt[]>([])
  const tracing = useRef(false)
  // the second press of a double-click: the path ends when the button is let go
  const ending = useRef(false)
  const [hover, setHover] = useState<Pt | null>(null)
  const [, redraw] = useState(0)
  const groupRef = useRef<Konva.Group | null>(null)
  const oneGesture = kind === 'line' || kind === 'scribble'

  const finish = (): void => {
    tracing.current = false
    const cmds = drawnMotionPath(kind, pts.current, grain)
    pts.current = []
    if (cmds) onDone(cmds)
    else onCancel()
  }
  const finishRef = useRef(finish)
  finishRef.current = finish

  useEffect(() => {
    const el = groupRef.current?.getStage()?.container()
    if (el) el.style.cursor = 'crosshair'
    const onUp = (): void => {
      const done = ending.current || (tracing.current && oneGesture)
      ending.current = false
      tracing.current = false
      if (done) finishRef.current()
    }
    const onKey = (e: KeyboardEvent): void => {
      if (e.key !== 'Enter' || oneGesture || inTextField()) return
      e.preventDefault()
      e.stopPropagation()
      finishRef.current()
    }
    window.addEventListener('mouseup', onUp)
    window.addEventListener('keydown', onKey, true)
    return () => {
      if (el) el.style.cursor = ''
      window.removeEventListener('mouseup', onUp)
      window.removeEventListener('keydown', onKey, true)
    }
  }, [oneGesture])

  const at = (): Pt | null => groupRef.current?.getRelativePointerPosition() ?? null
  const far = (p: Pt): boolean => {
    const last = pts.current[pts.current.length - 1]
    return !last || Math.hypot(p.x - last.x, p.y - last.y) >= grain
  }
  const shown = [...pts.current, ...(hover && !tracing.current && !oneGesture ? [hover] : [])]
  const cmds = drawnMotionPath(kind, shown, grain)
  return (
    <Group ref={groupRef} name="motion-path-draw">
      {/* over everything on the slide and the space around it: the gesture is the path's, whatever lies under it */}
      <Rect
        name="motion-path-draw-surface"
        x={-slideW}
        y={-slideH}
        width={slideW * 3}
        height={slideH * 3}
        fill="transparent"
        onMouseDown={(e: Konva.KonvaEventObject<MouseEvent>) => {
          e.cancelBubble = true
          const p = at()
          if (e.evt.button !== 0 || !p) return
          if (oneGesture) pts.current = [p]
          else if (e.evt.detail > 1) {
            // Konva's own double-click does not ask the two clicks to be in one place
            ending.current = true
            return
          } else if (far(p)) pts.current.push(p)
          tracing.current = kind !== 'curve'
          redraw((n) => n + 1)
        }}
        onMouseMove={() => {
          const p = at()
          if (!p) return
          if (!tracing.current) setHover(p)
          else if (kind === 'line') pts.current = [pts.current[0]!, p]
          else if (kind === 'scribble' || far(p)) pts.current.push(p)
          if (tracing.current) redraw((n) => n + 1)
        }}
        onClick={(e: Konva.KonvaEventObject<MouseEvent>) => {
          e.cancelBubble = true
        }}
        onDblClick={(e: Konva.KonvaEventObject<MouseEvent>) => {
          e.cancelBubble = true
        }}
        onContextMenu={(e: Konva.KonvaEventObject<PointerEvent>) => {
          e.cancelBubble = true
          e.evt.preventDefault()
        }}
      />
      {cmds && (
        <Path
          data={toSvgPath(cmds)}
          stroke={CANVAS_COLORS.motionPath.line}
          strokeWidth={1.5 * k}
          dash={[6 * k, 4 * k]}
          listening={false}
        />
      )}
    </Group>
  )
}
