import { pictureCropOf } from '@genoffice/docx-engine'

/**
 * DrawingML picture transform (pic a:xfrm rot / flipH / flipV) as CSS.
 * Flips mirror the source and rot turns the result; CSS applies functions
 * right-to-left, so the scale sits last.
 */
export function pictureTransformFns(
  rotDeg: number | null | undefined,
  flipH?: boolean | null,
  flipV?: boolean | null,
): string[] {
  const fns: string[] = []
  if (rotDeg) fns.push(`rotate(${Number(rotDeg)}deg)`)
  if (flipH) fns.push('scaleX(-1)')
  if (flipV) fns.push('scaleY(-1)')
  return fns
}

/**
 * Word turns a picture about the centre of its unrotated wp:extent and lets
 * the flow reserve the rotated bounding box. For a quarter turn that box is
 * the extent with its sides swapped: the visual sticks out (w-h)/2 above and
 * below the extent box and tucks in by the same amount left and right.
 * Returns that half-difference (0 for anything but 90°/270°).
 */
export function quarterTurnInsetPx(
  widthPx: number,
  heightPx: number,
  rotDeg: number | null | undefined,
): number {
  const rot = ((Math.round(Number(rotDeg ?? 0)) % 360) + 360) % 360
  if (rot !== 90 && rot !== 270) return 0
  if (!(widthPx > 0) || !(heightPx > 0)) return 0
  return (widthPx - heightPx) / 2
}

/** margins that grow an in-flow picture's layout box to its quarter-turned bounding box */
export function quarterTurnMarginCss(inset: number): string {
  if (!inset) return ''
  return `margin:${inset.toFixed(1)}px ${(-inset).toFixed(1)}px`
}

export interface HandleSides {
  west?: boolean
  east?: boolean
  north?: boolean
  south?: boolean
}

type BoxSize = { w: number; h: number }

/**
 * Where a picture's resize handles sit against its own sides: on the box the
 * turned picture covers ('bounds'), on a frame that turns with it ('turned'),
 * or on the extent box left where it was ('extent').
 */
export type HandleFrame = 'bounds' | 'turned' | 'extent'

export interface HandleAxes {
  /** the frame's width is the picture's height */
  swap: boolean
  turnDeg: number
  flipH: boolean
  flipV: boolean
}

export function handleAxesOf(
  rotDeg: number | null | undefined,
  frame: HandleFrame,
  flips: { flipH?: boolean | null; flipV?: boolean | null } = {},
): HandleAxes {
  const rot = ((Math.round(Number(rotDeg ?? 0)) % 360) + 360) % 360
  const turned = frame === 'turned'
  return {
    swap: frame === 'bounds' && (rot === 90 || rot === 270),
    turnDeg: turned ? rot : 0,
    flipH: turned && !!flips.flipH,
    flipV: turned && !!flips.flipV,
  }
}

/** a size along the frame's sides as one along the picture's, and back */
export function acrossAxes(axes: HandleAxes, size: BoxSize): BoxSize {
  return axes.swap ? { w: size.h, h: size.w } : size
}

/** a pointer move on the page along the sides of the handle frame */
export function dragAlongAxes(
  axes: HandleAxes,
  dx: number,
  dy: number,
): { dx: number; dy: number } {
  const a = (axes.turnDeg * Math.PI) / 180
  const cos = Math.cos(a)
  const sin = Math.sin(a)
  return {
    dx: (dx * cos + dy * sin) * (axes.flipH ? -1 : 1),
    dy: (dy * cos - dx * sin) * (axes.flipV ? -1 : 1),
  }
}

/**
 * How far the top left of the picture's extent moves on the page when a
 * handle takes it from `start` to `next` (both the picture's own size): the
 * side across from the handle stays put, and the picture turns about its centre.
 */
export function extentShiftPx(
  axes: HandleAxes,
  sides: HandleSides,
  start: BoxSize,
  next: BoxSize,
): { x: number; y: number } {
  const from = acrossAxes(axes, start)
  const to = acrossAxes(axes, next)
  const along = ((to.w - from.w) / 2) * (sides.west ? -1 : 1) * (axes.flipH ? -1 : 1)
  const down = ((to.h - from.h) / 2) * (sides.north ? -1 : 1) * (axes.flipV ? -1 : 1)
  const a = (axes.turnDeg * Math.PI) / 180
  const cos = Math.cos(a)
  const sin = Math.sin(a)
  return {
    x: along * cos - down * sin - (next.w - start.w) / 2,
    y: along * sin + down * cos - (next.h - start.h) / 2,
  }
}

const SIDES = ['top', 'right', 'bottom', 'left'] as const
const SIDE_INSET: Record<(typeof SIDES)[number], 1 | -1> = {
  top: 1,
  bottom: 1,
  left: -1,
  right: -1,
}

/**
 * Same footprint growth for a box that already carries positioning margins
 * (`;`-separated declarations): each side's inset folds into the declared
 * value instead of replacing it, so posOffset lifts and indents survive.
 */
export function foldQuarterTurnMargins(inset: number, declarations: string): string {
  const decls = declarations.split(';').filter(Boolean)
  if (!inset) return decls.join(';')
  const rest: string[] = []
  const margins: Record<string, string> = {}
  for (const decl of decls) {
    const m = /^margin-(top|right|bottom|left):(.+)$/.exec(decl.trim())
    if (m) margins[m[1]] = m[2].trim()
    else rest.push(decl)
  }
  for (const side of SIDES) {
    const add = SIDE_INSET[side] * inset
    const prior = margins[side]
    if (prior === undefined) margins[side] = `${add.toFixed(1)}px`
    else if (/^-?\d+(?:\.\d+)?px$/.test(prior))
      margins[side] = `${(parseFloat(prior) + add).toFixed(1)}px`
    else {
      const inner = /^calc\((.*)\)$/.exec(prior)?.[1] ?? prior
      margins[side] = `calc(${inner} + ${add.toFixed(1)}px)`
    }
  }
  return [...rest, ...SIDES.map((side) => `margin-${side}:${margins[side]}`)].join(';')
}

export interface PictureLayer {
  dataUrl: string
  x: number
  y: number
  w: number
  h: number
  crop?: { l: number; t: number; r: number; b: number }
  aspect?: number
}

/**
 * A cropped layer as an image of its own: the bitmap inside an SVG whose
 * viewBox is the kept window (a background cannot clip one layer). The SVG
 * carries the placed picture's proportions, which print keeps over the
 * background size.
 */
function layerUrl(layer: PictureLayer): string {
  const { crop } = layer
  // an SVG image loads nothing but inline data
  if (!crop || !layer.dataUrl.startsWith('data:')) return layer.dataUrl
  const h = 1000
  const w = Math.round(h * (layer.aspect ?? 1) * 100) / 100
  const fullW = w / (1 - crop.l - crop.r)
  const fullH = h / (1 - crop.t - crop.b)
  const n = (v: number) => String(Math.round(v * 100) / 100)
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${n(w)}" height="${h}" ` +
    `viewBox="${n(crop.l * fullW)} ${n(crop.t * fullH)} ${n(w)} ${h}" preserveAspectRatio="none">` +
    `<image href="${layer.dataUrl}" width="${n(fullW)}" height="${n(fullH)}" preserveAspectRatio="none"/></svg>`
  return `data:image/svg+xml,${encodeURIComponent(svg)}`
}

/**
 * A picture-only group paints its pictures bottom first as stacked background
 * images of one <img>, each at its fraction of the box. The src stays the
 * first picture so the element is a real image for every other path (the
 * engine keeps the group bytes); the pixels come from the backgrounds and the
 * src itself is shifted out of the box.
 */
export function pictureLayerDecls(layers: PictureLayer[] | null | undefined): string[] {
  if (!layers || layers.length === 0) return []
  const pct = (v: number) => `${(v * 100).toFixed(2)}%`
  const top = [...layers].reverse()
  return [
    `background-image:${top.map((l) => `url("${layerUrl(l)}")`).join(',')}`,
    `background-size:${top.map((l) => `${pct(l.w)} ${pct(l.h)}`).join(',')}`,
    // percentage positions place against the free space, so solve for the
    // offset that lands the layer's left/top edge at its fraction
    `background-position:${top.map((l) => `${edge(l.x, l.w)} ${edge(l.y, l.h)}`).join(',')}`,
    'background-repeat:no-repeat',
    // the layers are the picture: print must keep them like any bitmap
    '-webkit-print-color-adjust:exact',
    'print-color-adjust:exact',
    // natural size shifted out of the box: a percent offset would resolve to
    // zero under the default fill and leave the src painting over the layers
    'object-fit:none',
    'object-position:-100000px -100000px',
  ]
}

/**
 * The crop its file gives a picture in a line of text (a:srcRect, or the VML
 * crop attributes), as declarations of its <img>: the kept window is drawn
 * over the whole extent, a negative side leaves that share of it empty, and
 * the box itself stays what the file says. A picture of layers has none (each
 * layer carries its own).
 */
export function runPictureCropDecls(image: { xml?: string | null; layers?: unknown }): string[] {
  const crop = image.layers ? null : pictureCropOf(image.xml ?? '')
  if (!crop) return []
  const { l, t, r, b } = crop
  // Word draws nothing once the crop leaves no part of the picture
  if (l + r >= 1 || t + b >= 1) return ['object-fit:none', 'object-position:-100000px -100000px']
  const pct = (v: number) => `${Number((v * 100).toFixed(3))}%`
  // the window is stretched over the extent, also where the host's pictures keep their proportions
  return [`object-view-box:inset(${pct(t)} ${pct(r)} ${pct(b)} ${pct(l)})`, 'object-fit:fill']
}

/** runPictureCropDecls as a style object (the header / footer strips are drawn through React too) */
export function runPictureCropStyle(image: {
  xml?: string | null
  layers?: unknown
}): Record<string, string> {
  return Object.fromEntries(
    runPictureCropDecls(image).map((decl) => {
      const at = decl.indexOf(':')
      const name = decl.slice(0, at).replace(/-(\w)/g, (_, ch: string) => ch.toUpperCase())
      return [name, decl.slice(at + 1)]
    }),
  )
}

function edge(start: number, size: number): string {
  const free = 1 - size
  return Math.abs(free) < 1e-6 ? '0%' : `${((start / free) * 100).toFixed(2)}%`
}
