/**
 * Show ink overlay — the presenter view's pen/laser pointer, with the audience window mirroring
 * the same data. Coordinates are normalized 0..1 relative to the slide frame; each side restores
 * them at its own frame size.
 */
import React, { useEffect, useRef } from 'react'
import { HIGHLIGHTER_ALPHA } from '../ink'
import { HIGHLIGHTER_TIP, PEN_WIDTH, isStroke, type ShowStroke } from '../show-ink'

export type InkStroke = ShowStroke

export function InkLayer({
  strokes,
  laser,
  laserColor,
  width,
  height,
}: {
  strokes: InkStroke[]
  laser: { x: number; y: number } | null
  /** the laser dot's colour; left out, the style sheet's red */
  laserColor?: string
  width: number
  height: number
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null)

  useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    const dpr = window.devicePixelRatio || 1
    canvas.width = Math.round(width * dpr)
    canvas.height = Math.round(height * dpr)
    const ctx = canvas.getContext('2d')
    if (!ctx) return
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
    ctx.clearRect(0, 0, width, height)
    ctx.lineCap = 'round'
    ctx.lineJoin = 'round'
    for (const s of strokes) {
      if (!isStroke(s)) continue
      const at = (i: number) => [s.points[i]! * width, s.points[i + 1]! * height] as const
      ctx.beginPath()
      if (s.tool === 'pen') {
        ctx.globalAlpha = 1
        ctx.strokeStyle = s.color
        ctx.lineWidth = Math.max(1, width * PEN_WIDTH)
        ctx.moveTo(...at(0))
        // a press that never moved is a dot of the pen's size
        if (s.points.length === 2) ctx.lineTo(at(0)[0] + 0.01, at(0)[1])
        for (let i = 2; i < s.points.length; i += 2) ctx.lineTo(...at(i))
        ctx.stroke()
        continue
      }
      // the highlighter's upright rectangular tip, swept along the path. Painted solid
      // on a canvas of its own and laid on see-through, so the stroke does not darken
      // where it crosses itself.
      const solid = document.createElement('canvas')
      solid.width = canvas.width
      solid.height = canvas.height
      const paint = solid.getContext('2d')
      if (!paint) continue
      paint.setTransform(dpr, 0, 0, dpr, 0, 0)
      paint.fillStyle = s.color
      const hw = (width * HIGHLIGHTER_TIP.w) / 2
      const hh = (width * HIGHLIGHTER_TIP.h) / 2
      // the tip itself where the press began: all there is of a press that never moved
      paint.fillRect(at(0)[0] - hw, at(0)[1] - hh, hw * 2, hh * 2)
      for (let i = 2; i < s.points.length; i += 2) {
        const [x0, y0] = at(i - 2)
        const [x1, y1] = at(i)
        // the hull of the tip at both ends of the segment
        const sx = x1 >= x0 ? 1 : -1
        const sy = y1 >= y0 ? 1 : -1
        paint.beginPath()
        paint.moveTo(x0 - sx * hw, y0 - sy * hh)
        paint.lineTo(x0 + sx * hw, y0 - sy * hh)
        paint.lineTo(x1 + sx * hw, y1 - sy * hh)
        paint.lineTo(x1 + sx * hw, y1 + sy * hh)
        paint.lineTo(x1 - sx * hw, y1 + sy * hh)
        paint.lineTo(x0 - sx * hw, y0 + sy * hh)
        paint.closePath()
        paint.fill()
      }
      ctx.globalAlpha = HIGHLIGHTER_ALPHA
      ctx.setTransform(1, 0, 0, 1, 0, 0)
      ctx.drawImage(solid, 0, 0)
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
    }
  }, [strokes, width, height])

  return (
    <div className="ink-layer" style={{ width, height }}>
      <canvas ref={canvasRef} style={{ width, height }} />
      {laser && (
        <div
          className="ink-laser"
          // a pointer colour picked in the show, the same in both themes
          style={{
            left: laser.x * width,
            top: laser.y * height,
            ...(laserColor
              ? { background: laserColor, boxShadow: `0 0 12px 4px ${laserColor}` }
              : {}),
          }}
        />
      )}
    </div>
  )
}
