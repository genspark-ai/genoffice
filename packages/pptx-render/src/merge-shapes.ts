/**
 * Merge Shapes (union / combine / fragment / intersect / subtract): shape
 * outlines flattened to polygons in slide EMU, combined with polygon-clipping,
 * and returned as custom-geometry paths relative to each result's bounding box.
 * Curves are approximated by line segments.
 */
import polygonClipping from 'polygon-clipping'
import type {
  CustGeomPath,
  EmuRect,
  PictureElement,
  PictureSrcRect,
  SlideElement,
  TextElement,
} from '@genoffice/pptx-engine'
import { isConnectorPreset, isPillPreset, presetPath, presetPolygon } from './preset-geometry'
import { ellipseRing, flattenSvgPath, roundRectRing } from './scene3d'

export type MergeMode = 'union' | 'combine' | 'fragment' | 'intersect' | 'subtract'
export const MERGE_MODES: readonly MergeMode[] = [
  'union',
  'combine',
  'fragment',
  'intersect',
  'subtract',
]

type Pt = [number, number]
/** Polygons of [exterior, ...holes] rings, slide EMU. */
export type ShapeOutline = Pt[][][]

export interface MergedShape {
  box: EmuRect
  /** Path space = the box extents; exterior rings clockwise on screen, holes counter-clockwise */
  path: CustGeomPath
  /** The same rings in slide EMU, flat [x0, y0, x1, y1, …] */
  rings: number[][]
}

const ELLIPSE_SEGS = 72
const BEZIER_SEGS = 18
const CORNER_SEGS = 18
// 0.1 pt squared: slivers left by flattening two curves that share an edge
const MIN_AREA = 1270 * 1270

/** Closed fill rings in the element's own box, grouped per path (rings of one path are even-odd). */
function localRingGroups(el: TextElement | PictureElement): number[][][] | null {
  const { cx: w, cy: h } = el.transform.offset
  if ((el.type !== 'picture' && el.noGeometry) || !(w > 0) || !(h > 0)) return null
  if (el.customGeometry) {
    const g = el.customGeometry
    return [g.path, g.fillPath]
      .filter((d): d is string => !!d)
      .map((d) =>
        flattenSvgPath(d, BEZIER_SEGS).map((ring) => ring.map((v, i) => v * (i % 2 ? h : w))),
      )
  }
  const prst = el.presetGeometry
  if (isConnectorPreset(prst)) return null
  if (prst === 'ellipse' || prst === 'circle') return [[ellipseRing(w, h, ELLIPSE_SEGS)]]
  if (prst === 'roundRect') {
    const adj = Math.min(Math.max(el.adjust?.adj ?? 16667, 0), 50000)
    return [[roundRectRing(w, h, (Math.min(w, h) * adj) / 100000, CORNER_SEGS)]]
  }
  if (isPillPreset(prst)) return [[roundRectRing(w, h, Math.min(w, h) / 2, CORNER_SEGS)]]
  const rect = [[[0, 0, w, 0, w, h, 0, h]]]
  if (!prst || prst === 'rect') return rect
  const poly = presetPolygon(prst, w, h, el.adjust)
  if (poly) return [[poly]]
  const p = presetPath(prst, w, h, el.adjust)
  // The renderer draws presets it has no outline for as the plain box
  if (!p) return rect
  return [p.path, p.fillPath]
    .filter((d): d is string => !!d)
    .map((d) => flattenSvgPath(d, BEZIER_SEGS))
}

/**
 * The element's filled outline in slide EMU (flips, then rotation about the box
 * centre), or null when it has no closed outline (connectors, groups,
 * geometry-less placeholders, stroke-only presets). A picture's outline is the
 * shape it is cropped to, its frame when it is cropped to none.
 */
export function shapeOutline(el: SlideElement): ShapeOutline | null {
  if (el.type !== 'text' && el.type !== 'shape' && el.type !== 'picture') return null
  const groups = localRingGroups(el)
  if (!groups) return null
  const t = el.transform
  const o = t.offset
  const rad = (((t.rot ?? 0) / 60000) * Math.PI) / 180
  const cos = Math.cos(rad)
  const sin = Math.sin(rad)
  const toSlide = (x: number, y: number): Pt => {
    const dx = (t.flipH ? -1 : 1) * (x - o.cx / 2)
    const dy = (t.flipV ? -1 : 1) * (y - o.cy / 2)
    // "+ 0" turns a rounded -0 into 0
    return [
      Math.round(o.x + o.cx / 2 + dx * cos - dy * sin) + 0,
      Math.round(o.y + o.cy / 2 + dx * sin + dy * cos) + 0,
    ]
  }
  const parts: ShapeOutline[] = []
  for (const group of groups) {
    const polys = group
      .filter((ring) => ring.length >= 6)
      .map((ring) => {
        const pts: Pt[] = []
        for (let i = 0; i + 1 < ring.length; i += 2) pts.push(toSlide(ring[i]!, ring[i + 1]!))
        return [pts]
      })
    if (!polys.length) continue
    parts.push(polys.length > 1 ? polygonClipping.xor(polys[0]!, ...polys.slice(1)) : polys)
  }
  if (!parts.length) return null
  const outline =
    parts.length > 1
      ? polygonClipping.union(parts[0]!, ...parts.slice(1))
      : polygonClipping.union(parts[0]!)
  return outline.length ? outline : null
}

/** Signed area, positive when the ring runs clockwise on screen (y down). */
function signedArea(ring: Pt[]): number {
  let a = 0
  for (let i = 0, j = ring.length - 1; i < ring.length; j = i++) {
    a += ring[j]![0] * ring[i]![1] - ring[i]![0] * ring[j]![1]
  }
  return a / 2
}

/** Net area enclosed by rings whose holes run opposite to their exterior. */
export function ringsArea(rings: number[][]): number {
  let a = 0
  for (const r of rings) {
    for (let i = 0, j = r.length - 2; i < r.length; j = i, i += 2) {
      a += r[j]! * r[i + 1]! - r[i]! * r[j + 1]!
    }
  }
  return Math.abs(a / 2)
}

/** Integer EMU, without repeated or collinear points. */
function cleanRing(ring: Pt[]): Pt[] {
  let pts = ring.map(([x, y]): Pt => [Math.round(x) + 0, Math.round(y) + 0])
  // polygon-clipping closes its rings; with both copies present the wrap-around test would drop the point twice
  const last = pts[pts.length - 1]
  if (pts.length > 1 && last![0] === pts[0]![0] && last![1] === pts[0]![1]) pts.pop()
  for (let changed = true; changed && pts.length >= 3;) {
    changed = false
    const out: Pt[] = []
    for (let i = 0; i < pts.length; i++) {
      const prev = out.length ? out[out.length - 1]! : pts[pts.length - 1]!
      const cur = pts[i]!
      const next = pts[(i + 1) % pts.length]!
      const cross =
        (cur[0] - prev[0]) * (next[1] - cur[1]) - (cur[1] - prev[1]) * (next[0] - cur[0])
      if (cross === 0) changed = true
      else out.push(cur)
    }
    pts = out
  }
  return pts
}

function toMergedShape(outline: ShapeOutline): MergedShape | null {
  const rings: Pt[][] = []
  for (const poly of outline) {
    const exterior = cleanRing(poly[0] ?? [])
    const extArea = Math.abs(signedArea(exterior))
    if (exterior.length < 3 || extArea < MIN_AREA) continue
    const holes = poly
      .slice(1)
      .map(cleanRing)
      .filter((h) => h.length >= 3 && Math.abs(signedArea(h)) >= MIN_AREA)
    const net = holes.reduce((a, h) => a - Math.abs(signedArea(h)), extArea)
    if (net < MIN_AREA) continue
    rings.push(signedArea(exterior) > 0 ? exterior : exterior.reverse())
    for (const h of holes) rings.push(signedArea(h) < 0 ? h : h.reverse())
  }
  if (!rings.length) return null
  let minX = Infinity
  let minY = Infinity
  let maxX = -Infinity
  let maxY = -Infinity
  for (const [x, y] of rings.flat()) {
    minX = Math.min(minX, x)
    minY = Math.min(minY, y)
    maxX = Math.max(maxX, x)
    maxY = Math.max(maxY, y)
  }
  const cmds: CustGeomPath['cmds'] = []
  for (const ring of rings) {
    ring.forEach(([x, y], i) => cmds.push({ op: i ? 'L' : 'M', pts: [x - minX, y - minY] }))
    cmds.push({ op: 'Z', pts: [] })
  }
  return {
    box: { x: minX, y: minY, cx: maxX - minX, cy: maxY - minY },
    path: { w: maxX - minX, h: maxY - minY, cmds },
    rings: rings.map((ring) => ring.flat()),
  }
}

/** Every distinct region of the arrangement, one connected piece each. */
function fragments(outlines: ShapeOutline[]): ShapeOutline[] {
  let regions: ShapeOutline[] = [outlines[0]!]
  let covered = outlines[0]!
  for (const shape of outlines.slice(1)) {
    const next: ShapeOutline[] = []
    for (const region of regions) {
      next.push(polygonClipping.difference(region, shape))
      next.push(polygonClipping.intersection(region, shape))
    }
    next.push(polygonClipping.difference(shape, covered))
    covered = polygonClipping.union(covered, shape)
    regions = next.filter((r) => r.length)
  }
  return regions.flatMap((region) => region.map((poly) => [poly]))
}

/**
 * Combine outlines (first = the subject of "subtract"). Every mode but
 * fragment yields at most one shape, whose disjoint pieces and holes are
 * sub-paths; an empty array means nothing is left. polygon-clipping may throw
 * on degenerate input — callers turn that into their own error.
 */
export function mergeOutlines(outlines: ShapeOutline[], mode: MergeMode): MergedShape[] {
  const [first, ...rest] = outlines
  if (!first) return []
  let results: ShapeOutline[]
  if (mode === 'fragment') results = fragments(outlines)
  else if (!rest.length) results = [first]
  else if (mode === 'union') results = [polygonClipping.union(first, ...rest)]
  else if (mode === 'combine') results = [polygonClipping.xor(first, ...rest)]
  else if (mode === 'intersect') results = [polygonClipping.intersection(first, ...rest)]
  else results = [polygonClipping.difference(first, ...rest)]
  return results.map(toMergedShape).filter((s): s is MergedShape => !!s)
}

export interface MergedPicture {
  transform: PictureElement['transform']
  path: CustGeomPath
  srcRect: PictureSrcRect
}

/**
 * A merged piece as the picture it came from holds it: the picture keeps its
 * turn and flips, so the outline is expressed in that frame, and the crop moves
 * with the frame so the image stays where it was on the slide. Null when the
 * piece has no extent there.
 */
export function mergedPictureFrame(pic: PictureElement, piece: MergedShape): MergedPicture | null {
  const t = pic.transform
  const o = t.offset
  const rad = (((t.rot ?? 0) / 60000) * Math.PI) / 180
  const cos = Math.cos(rad)
  const sin = Math.sin(rad)
  const local = piece.rings.map((ring) => {
    const pts: Pt[] = []
    for (let i = 0; i + 1 < ring.length; i += 2) {
      const dx = ring[i]! - (o.x + o.cx / 2)
      const dy = ring[i + 1]! - (o.y + o.cy / 2)
      pts.push([
        Math.round((t.flipH ? -1 : 1) * (dx * cos + dy * sin) + o.cx / 2) + 0,
        Math.round((t.flipV ? -1 : 1) * (dy * cos - dx * sin) + o.cy / 2) + 0,
      ])
    }
    return pts
  })
  const xs = local.flat().map((p) => p[0])
  const ys = local.flat().map((p) => p[1])
  const x0 = Math.min(...xs)
  const y0 = Math.min(...ys)
  const w = Math.max(...xs) - x0
  const h = Math.max(...ys) - y0
  if (!(w > 0) || !(h > 0) || !(o.cx > 0) || !(o.cy > 0)) return null
  const cmds: CustGeomPath['cmds'] = []
  for (const ring of local) {
    ring.forEach(([x, y], i) => cmds.push({ op: i ? 'L' : 'M', pts: [x - x0, y - y0] }))
    cmds.push({ op: 'Z', pts: [] })
  }
  // the frame turns and flips about its own centre, so the new centre is the old one moved through both
  const dx = (t.flipH ? -1 : 1) * (x0 + w / 2 - o.cx / 2)
  const dy = (t.flipV ? -1 : 1) * (y0 + h / 2 - o.cy / 2)
  const mx = o.x + o.cx / 2 + dx * cos - dy * sin
  const my = o.y + o.cy / 2 + dx * sin + dy * cos
  const crop = pic.srcRect ?? { l: 0, t: 0, r: 0, b: 0 }
  // the frame shows this much of the image, so a frame fraction is that much of an image fraction
  const shownW = 1 - crop.l - crop.r
  const shownH = 1 - crop.t - crop.b
  return {
    transform: {
      ...t,
      offset: { x: Math.round(mx - w / 2), y: Math.round(my - h / 2), cx: w, cy: h },
    },
    path: { w, h, cmds },
    srcRect: {
      l: crop.l + (x0 / o.cx) * shownW,
      t: crop.t + (y0 / o.cy) * shownH,
      r: crop.r + ((o.cx - x0 - w) / o.cx) * shownW,
      b: crop.b + ((o.cy - y0 - h) / o.cy) * shownH,
    },
  }
}
