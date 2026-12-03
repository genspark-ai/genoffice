/**
 * The motion path of the effect picked on the Animations tab, drawn on the slide: a
 * dashed line from a green start to a red end. Dragging it moves the whole path; in
 * Edit Points its points and their curve handles are dragged, a double-click on the
 * line adds a point. Every change is one commit on release.
 */
import React, { useEffect, useMemo, useRef, useState } from 'react'
import { Group, Line, Path, Rect, RegularPolygon } from 'react-konva'
import type Konva from 'konva'
import { CANVAS_COLORS } from './canvas-colors'
import {
  insertVertex,
  moveControl,
  moveVertex,
  nearestOnPath,
  toSvgPath,
  vertices,
  type PathCmd,
} from './edit-points'
import {
  motionPathEnds,
  motionPathFromPx,
  motionPathToPx,
  moveMotionPath,
} from './motion-path-edit'

const POINT_SIZE = 7

export function MotionPathHandles({
  path,
  origin,
  slideW,
  slideH,
  zoom,
  chromeScale,
  editing,
  onChange,
}: {
  path: string
  /** the centre of the object the path moves (slide px) */
  origin: { x: number; y: number }
  slideW: number
  slideH: number
  zoom: number
  chromeScale: number
  /** Edit Points: the path shows its points */
  editing: boolean
  onChange: (path: string) => void
}) {
  const frame = useMemo(
    () => ({ x: origin.x, y: origin.y, w: slideW, h: slideH }),
    [origin.x, origin.y, slideW, slideH],
  )
  const base = useMemo(() => motionPathToPx(path, frame), [path, frame])
  const [live, setLive] = useState<PathCmd[] | null>(null)
  const [selected, setSelected] = useState<number | null>(null)
  const dragRef = useRef<{ cmds: PathCmd[]; sx: number; sy: number } | null>(null)
  useEffect(() => {
    if (!dragRef.current) setLive(null)
  }, [base])
  useEffect(() => {
    if (!editing) setSelected(null)
  }, [editing])
  const cmds = live ?? base
  if (!cmds) return null
  const colors = CANVAS_COLORS.motionPath
  const z = Math.max(zoom, 0.1)
  const k = chromeScale / z
  const size = POINT_SIZE * k
  const commit = (next: PathCmd[]) => {
    setLive(next)
    onChange(motionPathFromPx(next, frame))
  }
  const dragHandlers = (apply: (cmds: PathCmd[], dx: number, dy: number) => PathCmd[]) => ({
    draggable: true,
    onDragStart: (e: Konva.KonvaEventObject<DragEvent>) => {
      dragRef.current = { cmds, sx: e.target.x(), sy: e.target.y() }
    },
    onDragMove: (e: Konva.KonvaEventObject<DragEvent>) => {
      const d = dragRef.current
      if (d) setLive(apply(d.cmds, e.target.x() - d.sx, e.target.y() - d.sy))
    },
    onDragEnd: (e: Konva.KonvaEventObject<DragEvent>) => {
      const d = dragRef.current
      if (!d) return
      dragRef.current = null
      commit(apply(d.cmds, e.target.x() - d.sx, e.target.y() - d.sy))
    },
  })
  const square = (p: { x: number; y: number }, fill: string, stroke: string) => ({
    x: p.x,
    y: p.y,
    width: size,
    height: size,
    offsetX: size / 2,
    offsetY: size / 2,
    fill,
    stroke,
    strokeWidth: 1 / z,
  })
  const data = toSvgPath(cmds)
  const ends = motionPathEnds(cmds)
  const verts = editing ? vertices(cmds) : []
  const sel = selected != null ? verts[selected] : undefined
  const deg = (rad: number) => (rad * 180) / Math.PI + 90
  return (
    <Group name="motion-path">
      <Path
        data={data}
        stroke={colors.line}
        strokeWidth={1.5 * k}
        dash={[6 * k, 4 * k]}
        listening={false}
      />
      {ends && (
        <>
          <RegularPolygon
            x={ends.start.x}
            y={ends.start.y}
            sides={3}
            radius={6 * k}
            rotation={deg(ends.start.angle)}
            fill={colors.start}
            listening={false}
          />
          <RegularPolygon
            x={ends.end.x}
            y={ends.end.y}
            sides={3}
            radius={6 * k}
            rotation={deg(ends.end.angle)}
            fill={colors.end}
            listening={false}
          />
        </>
      )}
      {/* the grip: the whole path is dragged by it, or a point added in Edit Points */}
      <Path
        name="motion-path-grip"
        data={data}
        stroke={colors.line}
        strokeWidth={1 / z}
        opacity={0}
        hitStrokeWidth={12 * k}
        {...(editing
          ? {
              onDblClick: (e: Konva.KonvaEventObject<MouseEvent>) => {
                const p = e.target.getRelativePointerPosition()
                const hit = p && nearestOnPath(cmds, p.x, p.y)
                if (!hit || hit.dist > 12 * k) return
                const next = insertVertex(cmds, hit.cmd, hit.t)
                commit(next)
                setSelected(vertices(next).findIndex((v) => v.cmd === hit.cmd))
              },
            }
          : {
              draggable: true,
              onMouseEnter: (e: Konva.KonvaEventObject<MouseEvent>) => {
                const el = e.target.getStage()?.container()
                if (el) el.style.cursor = 'move'
              },
              onMouseLeave: (e: Konva.KonvaEventObject<MouseEvent>) => {
                const el = e.target.getStage()?.container()
                if (el) el.style.cursor = ''
              },
              onDragStart: () => {
                dragRef.current = { cmds, sx: 0, sy: 0 }
              },
              // the grip itself is carried by the drag; the path drawn follows it and it is put back on release
              onDragMove: (e: Konva.KonvaEventObject<DragEvent>) => {
                const d = dragRef.current
                if (d) setLive(moveMotionPath(d.cmds, e.target.x(), e.target.y()))
              },
              onDragEnd: (e: Konva.KonvaEventObject<DragEvent>) => {
                const d = dragRef.current
                if (!d) return
                dragRef.current = null
                const { x, y } = e.target.position()
                e.target.position({ x: 0, y: 0 })
                if (x || y) commit(moveMotionPath(d.cmds, x, y))
              },
            })}
      />
      {sel &&
        (['in', 'out'] as const).map((which) => {
          const h = which === 'in' ? sel.cIn : sel.cOut
          if (!h) return null
          return (
            <React.Fragment key={which}>
              <Line
                points={[sel.x, sel.y, h.x, h.y]}
                stroke={colors.line}
                strokeWidth={1 / z}
                listening={false}
              />
              <Rect
                name="motion-path-control"
                {...square(h, colors.control, colors.point)}
                {...dragHandlers((c, dx, dy) =>
                  moveControl(c, vertices(c)[selected!]!, which, dx, dy),
                )}
              />
            </React.Fragment>
          )
        })}
      {verts.map((v, i) => (
        <Rect
          key={i}
          name="motion-path-point"
          {...square(v, colors.point, colors.control)}
          {...(i === selected ? { stroke: colors.line, strokeWidth: 2 / z } : {})}
          onMouseDown={() => setSelected(i)}
          {...dragHandlers((c, dx, dy) => moveVertex(c, vertices(c)[i]!, dx, dy))}
        />
      ))}
    </Group>
  )
}
