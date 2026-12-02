/**
 * A motion path as the canvas edits it: absolute M/L/C/Z commands in slide px, the
 * path's own 0,0 being where its object sits. The file keeps fractions of the slide.
 */
import type { PathCmd } from './edit-points'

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
  const tokens = path.match(/[MLCZ]|-?(?:\d*\.\d+|\d+)(?:e-?\d+)?/gi) ?? []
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

/** Where the path starts and ends, and the way it is heading at each (radians). */
/**
 * The path drawn on the slide for the effect the Animations tab is on. Edit Points belongs
 * to the effect it was turned on for: another effect's path is drawn plain.
 */
export function canvasMotionPathOf(
  anim: { sourceId: string; effect: string; motionPath?: string } | undefined,
  index: number,
  shown: boolean,
  editedIndex: number | null,
): { sourceId: string; path: string; editing: boolean } | null {
  if (!shown || anim?.effect !== 'motionPath' || !anim.motionPath) return null
  return { sourceId: anim.sourceId, path: anim.motionPath, editing: editedIndex === index }
}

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
