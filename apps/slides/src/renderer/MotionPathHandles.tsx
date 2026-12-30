/**
 * A motion path drawn on the slide: a dashed line from a green start to a red end. A click
 * on it picks its effect. The path of the effect the Animations tab is on is the active
 * one: dragging its line moves the whole path, dragging its start or end marker turns and
 * stretches it about the other end; in Edit Points its points and their curve handles are
 * dragged, a double-click on the line adds a point, Delete takes the picked point away,
 * and a right-click opens PowerPoint's point menu. Every change is one commit on release.
 */
import React, { useEffect, useMemo, useRef, useState } from 'react'
import { Group, Line, Path, Rect, RegularPolygon } from 'react-konva'
import type Konva from 'konva'
import { CANVAS_COLORS } from './canvas-colors'
import {
  insertVertex,
  moveVertex,
  nearestOnPath,
  toSvgPath,
  vertices,
  type PathCmd,
} from './edit-points'
import { inTextField } from './keyboard-actions'
import { isModalOpen } from './modal-open'
import {
  addMotionPathPoint,
  closeMotionPath,
  deleteMotionPathPoint,
  motionPathEnds,
  motionPathFromPx,
  motionPathPointJoins,
  motionPathPointKind,
  motionPathToPx,
  moveMotionPath,
  moveMotionPathControl,
  openMotionPath,
  setMotionPathPointKind,
  stretchMotionPath,
  type PathPointKind,
  type PathPointMenuRow,
} from './motion-path-edit'

const POINT_SIZE = 7
const PASSIVE_OPACITY = 0.45

export function MotionPathHandles({
  path,
  origin,
  slideW,
  slideH,
  zoom,
  chromeScale,
  active,
  editing,
  onPick,
  onChange,
  onMenu,
}: {
  path: string
  /** the centre of the object the path moves (slide px) */
  origin: { x: number; y: number }
  slideW: number
  slideH: number
  zoom: number
  chromeScale: number
  /** the path of the effect the Animations tab is on: the one that is dragged */
  active: boolean
  /** Edit Points: the path shows its points */
  editing: boolean
  /** a click on the path: its effect becomes the selection */
  onPick: () => void
  onChange: (path: string) => void
  /** Edit Points: a right-click on a point or on the line (client px) */
  onMenu?: (rows: PathPointMenuRow[], x: number, y: number) => void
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
  // Corner Point moves nothing, so the choice is kept here until the path's points change
  const [corners, setCorners] = useState<ReadonlySet<number>>(new Set())
  useEffect(() => {
    if (!editing) setSelected(null)
  }, [editing])
  const cmds = live ?? base
  const pointCount = cmds ? vertices(cmds).length : 0
  useEffect(() => setCorners(new Set()), [pointCount, editing])
  const removeRef = useRef<() => boolean>(() => false)
  useEffect(() => {
    if (!editing || selected == null) return
    // ahead of the slide's own Delete, which would take the object away
    const onKey = (e: KeyboardEvent): void => {
      if ((e.key !== 'Delete' && e.key !== 'Backspace') || inTextField() || isModalOpen()) return
      e.preventDefault()
      e.stopPropagation()
      removeRef.current()
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [editing, selected])
  if (!cmds) return null
  const colors = CANVAS_COLORS.motionPath
  const z = Math.max(zoom, 0.1)
  const k = chromeScale / z
  const size = POINT_SIZE * k
  const commit = (next: PathCmd[]) => {
    setLive(next)
    onChange(motionPathFromPx(next, frame))
  }
  const dragHandlers = (
    apply: (cmds: PathCmd[], dx: number, dy: number) => PathCmd[],
    settle?: (node: Konva.Node, next: PathCmd[]) => void,
  ) => ({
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
      const next = apply(d.cmds, e.target.x() - d.sx, e.target.y() - d.sy)
      settle?.(e.target, next)
      commit(next)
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
  removeRef.current = () => {
    const next = selected != null && !dragRef.current && deleteMotionPathPoint(cmds, selected)
    if (!next) return false
    setSelected(null)
    commit(next)
    return true
  }
  const kindOf = (c: PathCmd[], i: number): PathPointKind =>
    corners.has(i) ? 'corner' : motionPathPointKind(c, i)
  const openMenu = (e: Konva.KonvaEventObject<PointerEvent>, point: number | null): void => {
    e.evt.preventDefault()
    e.cancelBubble = true
    if (!onMenu) return
    const p = e.target.getRelativePointerPosition()
    const hit = point == null && p ? nearestOnPath(cmds, p.x, p.y) : null
    const change = (next: PathCmd[] | null) =>
      next ? { run: () => commit(next) } : { disabled: true }
    const joins = point != null && motionPathPointJoins(cmds, point)
    const kind = joins ? kindOf(cmds, point!) : null
    const tie = (id: PathPointKind): PathPointMenuRow => ({
      id,
      checked: kind === id,
      disabled: !joins,
      run: () => {
        setCorners((had) => {
          const next = new Set(had)
          if (id === 'corner') next.add(point!)
          else next.delete(point!)
          return next
        })
        const next = setMotionPathPointKind(cmds, point!, id)
        if (next !== cmds) commit(next)
      },
    })
    if (point != null) setSelected(point)
    onMenu(
      [
        {
          id: 'add',
          ...change(
            point != null
              ? addMotionPathPoint(cmds, point)
              : hit
                ? insertVertex(cmds, hit.cmd, hit.t)
                : null,
          ),
        },
        { id: 'delete', ...change(point != null ? deleteMotionPathPoint(cmds, point) : null) },
        { id: 'open', ...change(openMotionPath(cmds)) },
        { id: 'close', ...change(closeMotionPath(cmds)) },
        { id: 'rule' },
        tie('smooth'),
        tie('straight'),
        tie('corner'),
      ],
      e.evt.clientX,
      e.evt.clientY,
    )
  }
  const data = toSvgPath(cmds)
  const ends = motionPathEnds(cmds)
  const verts = editing ? vertices(cmds) : []
  const sel = selected != null ? verts[selected] : undefined
  const deg = (rad: number) => (rad * 180) / Math.PI + 90
  const cursor =
    (kind: string) =>
    (e: Konva.KonvaEventObject<MouseEvent>): void => {
      const el = e.target.getStage()?.container()
      if (el) el.style.cursor = kind
    }
  const marker = (which: 'start' | 'end') => ({
    name: `motion-path-${which}`,
    x: ends![which].x,
    y: ends![which].y,
    sides: 3,
    radius: 6 * k,
    rotation: deg(ends![which].angle),
    fill: colors[which],
    ...(active && !editing
      ? {
          hitStrokeWidth: 8 * k,
          onMouseEnter: cursor('crosshair'),
          onMouseLeave: cursor(''),
          ...dragHandlers(
            (c, dx, dy) => {
              const from = motionPathEnds(c)![which]
              return stretchMotionPath(c, which, { x: from.x + dx, y: from.y + dy })
            },
            // a drop the path did not follow leaves the marker where the path ends
            (node, next) => node.position(motionPathEnds(next)![which]),
          ),
        }
      : { listening: false }),
  })
  return (
    <Group name="motion-path" opacity={active ? 1 : PASSIVE_OPACITY}>
      <Path
        data={data}
        stroke={colors.line}
        strokeWidth={1.5 * k}
        dash={[6 * k, 4 * k]}
        listening={false}
      />
      {/* the grip: a click picks the path, a drag moves the whole of it, or a point is added in Edit Points */}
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
              onContextMenu: (e: Konva.KonvaEventObject<PointerEvent>) => openMenu(e, null),
            }
          : !active
            ? { onClick: onPick, onMouseEnter: cursor('pointer'), onMouseLeave: cursor('') }
            : {
                draggable: true,
                onClick: onPick,
                onMouseEnter: cursor('move'),
                onMouseLeave: cursor(''),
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
      {ends && (
        <>
          <RegularPolygon {...marker('start')} />
          <RegularPolygon {...marker('end')} />
        </>
      )}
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
                  moveMotionPathControl(c, selected!, which, dx, dy, kindOf(c, selected!)),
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
          onContextMenu={(e: Konva.KonvaEventObject<PointerEvent>) => openMenu(e, i)}
          {...dragHandlers((c, dx, dy) => moveVertex(c, vertices(c)[i]!, dx, dy))}
        />
      ))}
    </Group>
  )
}
