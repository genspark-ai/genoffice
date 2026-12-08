/**
 * What Morph pairs between two slides, as PowerPoint was seen to do it. Two objects pair
 * when they are alike: the same kind of object with the same geometry, the same picture
 * and (when text is not cut into words or characters) the same text; colour, place, size
 * and turn may differ. The id and the name of an object do not make a pair: among objects
 * that are alike, one with the same id is taken first, then one with the same name, then
 * the nearest. Only the same name starting with `!!` pairs two objects whatever they are.
 * A group is one object and pairs only with a group: one with the same members standing
 * in it as before, or one in its place whose members were changed.
 */
import type {
  GroupRenderNode,
  PictureRenderNode,
  RenderNode,
  RenderSlide,
  ShapeRenderNode,
} from '@genoffice/pptx-render'
import type { ShapeKey } from '../shared/ipc'

export interface MorphPlan {
  /** sourceId of an object of the slide entered → the object of the slide left it comes from */
  fromOf: Map<string, RenderNode>
  /** objects of the slide left that nothing comes from */
  leaving: RenderNode[]
  /**
   * Paired objects of the slide entered (by sourceId) that are not painted as their partner:
   * a group's old picture fades as the new one comes (`fade`); a shape keeps its old
   * colours under the new ones coming over them (`over`), having the same outline.
   */
  blend: Map<string, 'fade' | 'over'>
}

/**
 * Which way a half turn goes: the sign single-precision arithmetic leaves in the cross
 * product of the two directions, which is how PowerPoint was measured to pick it
 * (0 to 180 and 270 to 90 against the clock, 180 to 0 and 90 to 270 with it).
 */
function halfTurnIsClockwise(fromDeg: number, toDeg: number): boolean {
  const f = Math.fround
  const rad = (deg: number): number => f(((((deg % 360) + 360) % 360) * Math.PI) / 180)
  const [a, b] = [rad(fromDeg), rad(toDeg)]
  return f(f(f(Math.cos(a)) * f(Math.sin(b))) - f(f(Math.sin(a)) * f(Math.cos(b)))) > 0
}

/**
 * The turn from one angle to another the short way: the same pose may be written as a
 * negative angle on one slide and a positive one on the other. Positive is clockwise.
 */
export function turnBetween(fromDeg: number, toDeg: number): number {
  const turn = ((((toDeg - fromDeg + 180) % 360) + 360) % 360) - 180
  // also a half turn when an angle rebuilt from a matrix falls a hair short of it
  if (180 - Math.abs(turn) >= 1e-6) return turn
  if (halfTurnIsClockwise(fromDeg, toDeg)) return turn > 0 ? turn : turn + 360
  return turn < 0 ? turn : turn - 360
}

/** The x of cubic-bezier(0.2, 0, 0.35, 1) solved for its y: how far a paired object is at `t` (0..1) */
export function morphEase(t: number): number {
  if (t <= 0 || t >= 1) return t <= 0 ? 0 : 1
  const at = (u: number, a: number, b: number): number =>
    3 * (1 - u) * (1 - u) * u * a + 3 * (1 - u) * u * u * b + u * u * u
  let [lo, hi] = [0, 1]
  for (let i = 0; i < 24; i++) {
    const mid = (lo + hi) / 2
    if (at(mid, 0.2, 0.35) < t) lo = mid
    else hi = mid
  }
  return at((lo + hi) / 2, 0, 1)
}

/** How much of an object with no partner on the slide left is seen at `t`: from half way, fast first */
export function arrivingOpacity(t: number): number {
  const u = Math.min(1, Math.max(0, (t - 0.5) / 0.5))
  return 1 - (1 - u) * (1 - u)
}

type Box = RenderNode['box']

/** Which way a pair is flipped on one slide and not on the other: across (`x`), down (`y`), both */
export function flipTurn(from: Box, to: Box): 'x' | 'y' | 'both' | null {
  const across = !from.flipH !== !to.flipH
  const down = !from.flipV !== !to.flipV
  return across && down ? 'both' : across ? 'x' : down ? 'y' : null
}

/**
 * How far a pair flipped on one side is turned over `q` (0..1) of the way, in radians. The
 * old picture goes from facing us to its back; the new one, drawn flipped, is the same card
 * seen half a turn behind, so both are edge-on half way and the new one ends facing us.
 */
export const turnAngle = (q: number, entered: boolean): number => Math.PI * (entered ? q - 1 : q)

/**
 * A pair flipped both ways on one side: how large it is `q` (0..1) of the way. It shrinks to
 * a point at its middle and grows back turned over, so the picture of the slide left ends
 * as its own half turn and the new one starts as one.
 */
export const collapseScale = (q: number, entered: boolean): number =>
  entered ? 2 * q - 1 : 1 - 2 * q

/** The camera's distance over the slide's width, as the turn was measured: 60 degrees across */
export const TURN_CAMERA = 0.866

export interface CardTurn {
  /** the axis the card shrinks along: `x` is a turn about its upright axis */
  axis: 'x' | 'y'
  angle: number
  /** the slide's middle, where the camera looks, and its distance */
  eye: { x: number; y: number }
  camera: number
}

/** How much larger a point `depth` towards the camera is seen */
const nearness = (depth: number, camera: number): number => camera / Math.max(1, camera - depth)

/**
 * A card of `size` along its turned side, cut into strips each seen at one depth: `lo` and
 * `hi` are shares of the size from the card's middle, `near` how much larger the strip is
 * seen from the slide's middle. `reach` is how far the card is from that middle: the
 * farther, the more a step between two strips shows, and the more strips there are. The
 * strips come the farthest first, as they are painted.
 */
export function turnStrips(
  size: number,
  turn: Pick<CardTurn, 'angle' | 'camera'>,
  reach: number,
): Array<{ lo: number; hi: number; near: number }> {
  const deep = Math.sin(turn.angle) * size
  const step = Math.abs(nearness(deep / 2, turn.camera) - nearness(-deep / 2, turn.camera))
  const count = Math.min(64, Math.max(8, Math.ceil(reach * step)))
  const strips = Array.from({ length: count }, (_, i) => {
    const lo = i / count - 0.5
    const hi = (i + 1) / count - 0.5
    return { lo, hi, near: nearness(((lo + hi) / 2) * deep, turn.camera) }
  })
  return deep < 0 ? strips.reverse() : strips
}

/** The four corners of a `w` by `h` card at `center`, turned in the slide by `rotationDeg`, as its turn shows them */
export function turnedCorners(
  center: { x: number; y: number },
  w: number,
  h: number,
  rotationDeg: number,
  turn: CardTurn,
): Array<{ x: number; y: number }> {
  const [cos, sin] = [Math.cos(turn.angle), Math.sin(turn.angle)]
  const rot = (rotationDeg * Math.PI) / 180
  return [
    [-1, -1],
    [1, -1],
    [1, 1],
    [-1, 1],
  ].map(([sx, sy]) => {
    const [u, v] = [(sx! * w) / 2, (sy! * h) / 2]
    const [x, y] = turn.axis === 'x' ? [u * cos, v] : [u, v * cos]
    const near = nearness((turn.axis === 'x' ? u : v) * sin, turn.camera)
    const px = center.x + x * Math.cos(rot) - y * Math.sin(rot)
    const py = center.y + x * Math.sin(rot) + y * Math.cos(rot)
    return { x: turn.eye.x + (px - turn.eye.x) * near, y: turn.eye.y + (py - turn.eye.y) * near }
  })
}

const isShape = (n: RenderNode): n is ShapeRenderNode => n.type === 'shape' || n.type === 'text'

const textOf = (n: ShapeRenderNode): string =>
  (n.text?.lines ?? [])
    .flatMap((line) => line.runs.map((r) => r.text))
    .join('')
    .replace(/\s+/g, '')

/** What two objects must share to be a pair; a group's members in any order */
function likeness(n: RenderNode, withText: boolean): string {
  if (isShape(n)) {
    const geometry = n.presetGeometry ?? (n.line ? 'line' : n.pathData ? 'custom' : 'rect')
    return `shape:${geometry}:${withText ? textOf(n) : ''}`
  }
  if (n.type === 'picture') return `picture:${(n as PictureRenderNode).dataUrl ?? ''}`
  if (n.type === 'group') {
    const members = n.children.map((c) => likeness(c, true)).sort()
    return `group(${members.join(',')})`
  }
  return n.type
}

/** What a shape is filled and outlined with, its text left out */
const body = (n: ShapeRenderNode): string => JSON.stringify([n.fill, n.fillOverlay, n.stroke])

/** What an object is painted with, its place and size left out */
function paint(n: RenderNode): string {
  if (isShape(n)) {
    const runs = (n.text?.lines ?? []).flatMap((line) =>
      line.runs.map((r) => [r.text, r.color, r.fontSizePx, r.fontFamily, r.bold, r.italic]),
    )
    return JSON.stringify([likeness(n, true), n.fill, n.fillOverlay, n.stroke, runs])
  }
  if (n.type === 'group') return `(${n.children.map(paint).join(',')})`
  return likeness(n, true)
}

const near = (a: number, b: number): boolean => Math.abs(a - b) <= 0.005

/** Whether the members of `t` are those of `f` one for one, each standing in its group as it stood */
function standAlike(f: GroupRenderNode, t: GroupRenderNode): boolean {
  if (f.children.length !== t.children.length) return false
  const [fw, fh, tw, th] = [f.box.w, f.box.h, t.box.w, t.box.h].map((v) => Math.max(1, v))
  return t.children.every((c, i) => {
    const d = f.children[i]!
    const [a, b] = [d.box, c.box]
    return (
      likeness(d, true) === likeness(c, true) &&
      near(a.x / fw!, b.x / tw!) &&
      near(a.y / fh!, b.y / th!) &&
      near(a.w / fw!, b.w / tw!) &&
      near(a.h / fh!, b.h / th!) &&
      near(turnBetween(a.rotationDeg, b.rotationDeg), 0) &&
      !a.flipH === !b.flipH &&
      !a.flipV === !b.flipV &&
      (c.type !== 'group' || d.type !== 'group' || standAlike(d, c))
    )
  })
}

/** Whether one of two frames has its middle inside the other: a group changed where it is */
function inPlace(a: RenderNode['box'], b: RenderNode['box']): boolean {
  const holds = (o: RenderNode['box'], i: RenderNode['box']): boolean =>
    i.centerX >= o.x && i.centerX <= o.x + o.w && i.centerY >= o.y && i.centerY <= o.y + o.h
  return holds(a, b) || holds(b, a)
}

function alike(f: RenderNode, t: RenderNode, withText: boolean): boolean {
  if ((f.type === 'group') !== (t.type === 'group')) return false
  if (f.type !== 'group' || t.type !== 'group')
    return likeness(f, withText) === likeness(t, withText)
  return standAlike(f, t) || (likeness(f, true) === likeness(t, true) && inPlace(f.box, t.box))
}

const forced = (name: string | undefined): name is string => !!name && name.startsWith('!!')

/**
 * `withText` is off when Morph cuts text into words or characters: two shapes then pair
 * whatever they say, and their words travel. Text inside a group always counts.
 */
export function morphPlan(
  from: RenderSlide,
  to: RenderSlide,
  fromKeys: readonly ShapeKey[],
  toKeys: readonly ShapeKey[],
  withText = true,
): MorphPlan {
  const fk = new Map(fromKeys.map((k) => [k.sourceId, k]))
  const tk = new Map(toKeys.map((k) => [k.sourceId, k]))
  const olds = from.nodes.filter((n) => !n.decoration)
  const news = to.nodes.filter((n) => !n.decoration)
  const used = new Set<RenderNode>()
  const fromOf = new Map<string, RenderNode>()
  const pair = (t: RenderNode, f: RenderNode): void => {
    used.add(f)
    fromOf.set(t.sourceId, f)
  }
  /** Each object not yet paired with the first free one of the slide left that `fits` it */
  const pass = (fits: (f: RenderNode, t: RenderNode) => boolean): void => {
    for (const t of news) {
      if (fromOf.has(t.sourceId)) continue
      const f = olds.find((o) => !used.has(o) && fits(o, t))
      if (f) pair(t, f)
    }
  }
  const nameOf = (keys: Map<string, ShapeKey>, n: RenderNode) => keys.get(n.sourceId)?.name
  const spidOf = (keys: Map<string, ShapeKey>, n: RenderNode) => keys.get(n.sourceId)?.spid
  pass((f, t) => forced(nameOf(tk, t)) && nameOf(fk, f) === nameOf(tk, t))
  pass((f, t) => spidOf(tk, t) != null && spidOf(fk, f) === spidOf(tk, t) && alike(f, t, withText))
  pass((f, t) => !!nameOf(tk, t) && nameOf(fk, f) === nameOf(tk, t) && alike(f, t, withText))

  // the rest by likeness alone, the nearest two first
  const open: Array<{ f: RenderNode; t: RenderNode; far: number }> = []
  for (const t of news) {
    if (fromOf.has(t.sourceId)) continue
    for (const f of olds) {
      if (used.has(f) || !alike(f, t, withText)) continue
      const far = Math.hypot(f.box.centerX - t.box.centerX, f.box.centerY - t.box.centerY)
      open.push({ f, t, far })
    }
  }
  open.sort((a, b) => a.far - b.far)
  for (const { f, t } of open) if (!used.has(f) && !fromOf.has(t.sourceId)) pair(t, f)

  const blend: MorphPlan['blend'] = new Map()
  for (const t of news) {
    const f = fromOf.get(t.sourceId)
    if (!f) continue
    if (t.type === 'group' && f.type === 'group') {
      if (!standAlike(f, t) || paint(f) !== paint(t)) blend.set(t.sourceId, 'fade')
    } else if (isShape(t) && isShape(f)) {
      if (likeness(f, true) === likeness(t, true) && body(f) !== body(t))
        blend.set(t.sourceId, 'over')
    }
  }
  return { fromOf, leaving: olds.filter((n) => !used.has(n)), blend }
}
