/**
 * A motion path as the canvas edits it: absolute M/L/C/Z commands in slide px, the
 * path's own 0,0 being where its object sits. The file keeps fractions of the slide.
 */
import { motionPathTokenRe } from '@genoffice/pptx-engine/anim-presets'
import { deleteVertex, insertVertex, moveControl, vertices, type PathCmd } from './edit-points'

interface Frame {
  /** the object's centre: the path's 0,0 (slide px) */
  x: number
  y: number
  /** slide size (px) */
  w: number
  h: number
}

/** The path in slide px; relative commands are made absolute. Null when it has no points. */
export function motionPathToPx(path: string, f: Frame): PathCmd[] | null {
  const tokens = path.match(motionPathTokenRe('MLCZ')) ?? []
  const out: PathCmd[] = []
  let cmd = ''
  let rel = false
  let i = 0
  let cx = 0
  let cy = 0
  let sx = 0
  let sy = 0
  const pt = (): [number, number] => {
    const x = (rel ? cx : 0) + Number(tokens[i++] ?? 0)
    const y = (rel ? cy : 0) + Number(tokens[i++] ?? 0)
    return [x, y]
  }
  const px = (p: [number, number]): number[] => [f.x + p[0] * f.w, f.y + p[1] * f.h]
  while (i < tokens.length) {
    const t = tokens[i]!
    if (/^[MLCZ]$/i.test(t)) {
      cmd = t.toUpperCase()
      rel = t !== cmd
      i++
      if (cmd === 'Z') {
        out.push({ op: 'Z', pts: [] })
        cx = sx
        cy = sy
      }
      continue
    }
    if (cmd === 'M') {
      const p = pt()
      ;[cx, cy] = p
      ;[sx, sy] = p
      out.push({ op: 'M', pts: px(p) })
      cmd = 'L'
    } else if (cmd === 'L') {
      const p = pt()
      ;[cx, cy] = p
      out.push({ op: 'L', pts: px(p) })
    } else if (cmd === 'C') {
      const a = pt()
      const b = pt()
      const p = pt()
      ;[cx, cy] = p
      out.push({ op: 'C', pts: [...px(a), ...px(b), ...px(p)] })
    } else i++
  }
  return out.length > 1 && out[0]!.op === 'M' ? out : null
}

const num = (v: number): string => String(Math.round(v * 100000) / 100000)

/** The path back in fractions of the slide, as the file keeps it. */
export function motionPathFromPx(cmds: readonly PathCmd[], f: Frame): string {
  return cmds
    .map((c) => {
      if (c.op === 'Z') return 'Z'
      const vals = c.pts.map((v, i) => num(i % 2 ? (v - f.y) / f.h : (v - f.x) / f.w))
      return `${c.op} ${vals.join(' ')}`
    })
    .join(' ')
}

export function moveMotionPath(cmds: readonly PathCmd[], dx: number, dy: number): PathCmd[] {
  return cmds.map((c) => ({ op: c.op, pts: c.pts.map((v, i) => v + (i % 2 ? dy : dx)) }))
}

/** Edit Points: the path without one of its points. Null when it would be left with one. */
export function deleteMotionPathPoint(cmds: PathCmd[], index: number): PathCmd[] | null {
  const v = vertices(cmds)[index]
  return v ? deleteVertex(cmds, v, 2, true) : null
}

export type PathDrawKind = 'curve' | 'freeform' | 'line' | 'scribble'
type Pt = { x: number; y: number }

const apart = (a: Pt, b: Pt, by: number): boolean => Math.hypot(a.x - b.x, a.y - b.y) >= by

/** The points without the ones a hand at rest or the two clicks of a double-click repeat. */
const distinct = (pts: readonly Pt[], by: number): Pt[] =>
  pts.filter((p, i) => i === 0 || apart(p, pts[i - 1]!, by))

/**
 * The path a drawing gesture leaves, in slide px, from where the button went down: a line,
 * corners joined by straight runs, points joined by a smooth curve (Catmull-Rom), or a
 * freehand trace, sample by sample. Null when the gesture went nowhere.
 */
export function drawnMotionPath(
  kind: PathDrawKind,
  points: readonly Pt[],
  grain: number,
): PathCmd[] | null {
  // Scribble keeps every sample of the pointer, as PowerPoint does
  const scribble = kind === 'scribble' && points.some((p) => apart(p, points[0]!, grain))
  let pts = distinct(points, scribble ? Number.EPSILON : grain)
  if (pts.length < 2) return null
  if (kind === 'line') pts = [pts[0]!, pts[pts.length - 1]!]
  const out: PathCmd[] = [{ op: 'M', pts: [pts[0]!.x, pts[0]!.y] }]
  for (let i = 1; i < pts.length; i++) {
    const p1 = pts[i - 1]!
    const p2 = pts[i]!
    if (kind !== 'curve' || pts.length === 2) {
      out.push({ op: 'L', pts: [p2.x, p2.y] })
      continue
    }
    const p0 = pts[i - 2]
    const p3 = pts[i + 1]
    let c1 = p0 && { x: p1.x + (p2.x - p0.x) / 6, y: p1.y + (p2.y - p0.y) / 6 }
    let c2 = p3 && { x: p2.x - (p3.x - p1.x) / 6, y: p2.y - (p3.y - p1.y) / 6 }
    // at an end of the curve the handle lies halfway between the end and the segment's other handle
    c2 ??= { x: (p2.x + c1!.x) / 2, y: (p2.y + c1!.y) / 2 }
    c1 ??= { x: (p1.x + c2.x) / 2, y: (p1.y + c2.y) / 2 }
    out.push({ op: 'C', pts: [c1.x, c1.y, c2.x, c2.y, p2.x, p2.y] })
  }
  return out
}

export type PathPointKind = 'smooth' | 'straight' | 'corner'

type PathPointMenuId =
  | 'add'
  | 'delete'
  | 'open'
  | 'close'
  | PathPointKind
  /** a rule between the groups of the menu */
  | 'rule'

export interface PathPointMenuRow {
  id: PathPointMenuId
  disabled?: boolean
  checked?: boolean
  run?: () => void
}

const closesOnStart = (cmds: readonly PathCmd[]): boolean => {
  const last = cmds[cmds.length - 1]
  const start = cmds[0]
  if (!last || !start || last.op === 'Z' || cmds.length < 3) return false
  const n = last.pts.length
  return (
    Math.abs(last.pts[n - 2]! - start.pts[0]!) < 0.01 &&
    Math.abs(last.pts[n - 1]! - start.pts[1]!) < 0.01
  )
}

const oneSubpath = (cmds: readonly PathCmd[]): boolean =>
  cmds.filter((c) => c.op === 'M').length === 1 &&
  cmds.every((c, i) => c.op !== 'Z' || i === cmds.length - 1)

/** The path ends where it starts: by a closing Z or by its last point. */
export function motionPathClosed(cmds: readonly PathCmd[]): boolean {
  return cmds[cmds.length - 1]?.op === 'Z' || closesOnStart(cmds)
}

/** Close Path: a straight run from the last point back to the first. Null when it is closed already. */
export function closeMotionPath(cmds: readonly PathCmd[]): PathCmd[] | null {
  if (!oneSubpath(cmds) || motionPathClosed(cmds) || vertices([...cmds]).length < 3) return null
  return [...cmds, { op: 'Z', pts: [] }]
}

/** Open Path: the run that closes the path is taken away. Null when it is open already. */
export function openMotionPath(cmds: readonly PathCmd[]): PathCmd[] | null {
  if (!oneSubpath(cmds) || !motionPathClosed(cmds)) return null
  const open = cmds[cmds.length - 1]!.op === 'Z' ? cmds.slice(0, -1) : [...cmds]
  // a last point drawn onto the first leaves its own run as the one that closes
  return closesOnStart(open) ? open.slice(0, -1) : open
}

/** Add Point on a point: a new one halfway along the run that leaves it, or reaches it at the end. */
export function addMotionPathPoint(cmds: PathCmd[], index: number): PathCmd[] | null {
  const verts = vertices(cmds)
  const v = verts[index]
  if (!v) return null
  const next = verts[index + 1]
  const closing = cmds[v.cmd + 1]
  const seg = next ? next.cmd : closing && closing.op !== 'M' ? v.cmd + 1 : v.cmd
  return cmds[seg]!.op === 'M' ? null : insertVertex(cmds, seg, 0.5)
}

/**
 * How a point's two handles are tied, read from where they lie: in line and as long as each
 * other (smooth), in line (straight), or free (corner). A point without both is a corner.
 */
export function motionPathPointKind(cmds: PathCmd[], index: number): PathPointKind {
  const v = vertices(cmds)[index]
  if (!v?.cIn || !v.cOut) return 'corner'
  const ax = v.cIn.x - v.x
  const ay = v.cIn.y - v.y
  const bx = v.cOut.x - v.x
  const by = v.cOut.y - v.y
  const la = Math.hypot(ax, ay)
  const lb = Math.hypot(bx, by)
  if (la < 1e-6 || lb < 1e-6) return 'corner'
  const inLine = Math.abs(ax * by - ay * bx) <= 0.02 * la * lb && ax * bx + ay * by < 0
  if (!inLine) return 'corner'
  return Math.abs(la - lb) <= 0.02 * Math.max(la, lb) ? 'smooth' : 'straight'
}

/** A point with a run on each side: only such a point has two handles to tie. */
export function motionPathPointJoins(cmds: PathCmd[], index: number): boolean {
  const verts = vertices(cmds)
  const v = verts[index]
  if (!v || !oneSubpath(cmds)) return false
  const closed = cmds[cmds.length - 1]!.op === 'Z' && verts.length > 2
  return closed || (index > 0 && index < verts.length - 1)
}

const curved = (cmds: PathCmd[], i: number, from: { x: number; y: number }): void => {
  const c = cmds[i]!
  if (c.op !== 'L') return
  const [x, y] = c.pts as [number, number]
  cmds[i] = {
    op: 'C',
    pts: [
      from.x + (x - from.x) / 3,
      from.y + (y - from.y) / 3,
      from.x + ((x - from.x) * 2) / 3,
      from.y + ((y - from.y) * 2) / 3,
      x,
      y,
    ],
  }
}

/**
 * Smooth Point / Straight Point: the runs on both sides become curves and the two handles
 * are put in one line through the point, as long as each other for a smooth one. Corner
 * Point leaves the path as it is: its handles are simply free from then on.
 */
export function setMotionPathPointKind(
  cmds: PathCmd[],
  index: number,
  kind: PathPointKind,
): PathCmd[] {
  if (kind === 'corner' || !motionPathPointJoins(cmds, index)) return cmds
  const out = cmds.map((c) => ({ op: c.op, pts: [...c.pts] }))
  if (out[out.length - 1]!.op === 'Z' && vertices(out)[0]!.dup == null) {
    // the run a Z closes with is written out, so that it can bend
    out.splice(out.length - 1, 0, { op: 'L', pts: out[0]!.pts.slice(0, 2) })
  }
  const at = vertices(out)[index]!
  const into = at.dup ?? at.cmd
  const prev = out[into - 1]!
  curved(out, into, { x: prev.pts[prev.pts.length - 2]!, y: prev.pts[prev.pts.length - 1]! })
  curved(out, at.cmd + 1, at)
  const v = vertices(out)[index]!
  if (!v.cIn || !v.cOut) return cmds
  let dx = v.cOut.x - v.cIn.x
  let dy = v.cOut.y - v.cIn.y
  const len = Math.hypot(dx, dy)
  if (len < 1e-6) return cmds
  dx /= len
  dy /= len
  const la = Math.hypot(v.cIn.x - v.x, v.cIn.y - v.y)
  const lb = Math.hypot(v.cOut.x - v.x, v.cOut.y - v.y)
  const [a, b] = kind === 'smooth' ? [(la + lb) / 2, (la + lb) / 2] : [la || lb, lb || la]
  out[v.cIn.cmd]!.pts.splice(v.cIn.i, 2, v.x - dx * a, v.y - dy * a)
  out[v.cOut.cmd]!.pts.splice(v.cOut.i, 2, v.x + dx * b, v.y + dy * b)
  return out
}

/**
 * A handle dragged on a point of the given kind: the handle across the point turns with
 * it, and on a smooth point is kept as long.
 */
export function moveMotionPathControl(
  cmds: PathCmd[],
  index: number,
  which: 'in' | 'out',
  dx: number,
  dy: number,
  kind: PathPointKind,
): PathCmd[] {
  const out = moveControl(cmds, vertices(cmds)[index]!, which, dx, dy)
  const v = vertices(out)[index]!
  const moved = which === 'in' ? v.cIn : v.cOut
  const other = which === 'in' ? v.cOut : v.cIn
  if (kind === 'corner' || !moved || !other) return out
  const mx = moved.x - v.x
  const my = moved.y - v.y
  const len = Math.hypot(mx, my)
  if (len < 1e-6) return out
  const keep = kind === 'smooth' ? len : Math.hypot(other.x - v.x, other.y - v.y)
  out[other.cmd]!.pts.splice(other.i, 2, v.x - (mx / len) * keep, v.y - (my / len) * keep)
  return out
}

export interface CanvasMotionPath {
  /** the effect's row in the slide's list */
  row: number
  sourceId: string
  path: string
  /** the effect the Animations tab is on: its path is the one dragged */
  active: boolean
  editing: boolean
}

/**
 * The paths drawn on the slide while the Animations tab or pane is open: one for each path
 * effect, the one the tab is on last so that it lies on top. Edit Points belongs to the
 * effect it was turned on for: another effect's path is drawn plain.
 */
export function canvasMotionPathsOf(
  animations: ReadonlyArray<{ sourceId: string; effect: string; motionPath?: string }>,
  timingIdx: number,
  shown: boolean,
  editedIndex: number | null,
): CanvasMotionPath[] {
  if (!shown) return []
  // the steps of one effect (a text build) share its path
  const drawn = new Map<string, CanvasMotionPath>()
  animations.forEach((a, row) => {
    if (a.effect !== 'motionPath' || !a.motionPath) return
    const key = `${a.sourceId}\n${a.motionPath}`
    const active = row === timingIdx
    if (drawn.has(key) && !active) return
    const editing = active && editedIndex === row
    drawn.set(key, { row, sourceId: a.sourceId, path: a.motionPath, active, editing })
  })
  return [...drawn.values()].sort((a, b) => Number(a.active) - Number(b.active))
}

/**
 * An end of the path dragged to a point: the path is turned and scaled about its other end,
 * so a line gets the new length and direction and any other path keeps its shape. A path
 * that ends where it starts has no other end to turn about and is moved instead.
 */
export function stretchMotionPath(
  cmds: readonly PathCmd[],
  end: 'start' | 'end',
  to: { x: number; y: number },
): PathCmd[] {
  const ends = motionPathEnds(cmds)
  if (!ends) return [...cmds]
  const from = ends[end]
  const pivot = ends[end === 'start' ? 'end' : 'start']
  const ax = from.x - pivot.x
  const ay = from.y - pivot.y
  const len2 = ax * ax + ay * ay
  if (len2 < 1e-6) return moveMotionPath(cmds, to.x - from.x, to.y - from.y)
  const bx = to.x - pivot.x
  const by = to.y - pivot.y
  // a path of no length could not be picked up again
  if (bx * bx + by * by < 1) return [...cmds]
  const cos = (ax * bx + ay * by) / len2
  const sin = (ax * by - ay * bx) / len2
  return cmds.map((c) => {
    const pts = [...c.pts]
    for (let i = 0; i < pts.length; i += 2) {
      const x = pts[i]! - pivot.x
      const y = pts[i + 1]! - pivot.y
      pts[i] = pivot.x + x * cos - y * sin
      pts[i + 1] = pivot.y + x * sin + y * cos
    }
    return { op: c.op, pts }
  })
}

/** Where the path starts and ends, and the way it is heading at each (radians). */
export function motionPathEnds(cmds: readonly PathCmd[]): {
  start: { x: number; y: number; angle: number }
  end: { x: number; y: number; angle: number }
} | null {
  const pts: Array<[number, number]> = []
  let first: [number, number] | null = null
  for (const c of cmds) {
    if (c.op === 'Z') {
      if (first) pts.push(first)
      continue
    }
    for (let i = 0; i < c.pts.length; i += 2) pts.push([c.pts[i]!, c.pts[i + 1]!])
    if (c.op === 'M') first = [c.pts[0]!, c.pts[1]!]
  }
  if (pts.length < 2) return null
  const heading = (a: [number, number], from: number, step: number): number => {
    // the first point that is not on top of `a` gives the direction
    for (let i = from; i >= 0 && i < pts.length; i += step) {
      const b = pts[i]!
      if (Math.hypot(b[0] - a[0], b[1] - a[1]) > 1e-6) {
        return step > 0
          ? Math.atan2(b[1] - a[1], b[0] - a[0])
          : Math.atan2(a[1] - b[1], a[0] - b[0])
      }
    }
    return 0
  }
  const s = pts[0]!
  const e = pts[pts.length - 1]!
  return {
    start: { x: s[0], y: s[1], angle: heading(s, 1, 1) },
    end: { x: e[0], y: e[1], angle: heading(e, pts.length - 2, -1) },
  }
}
