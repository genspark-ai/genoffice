import { pictureCropOf, turnedBoxOf, type ImageEffects } from '@genoffice/docx-engine'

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

/** how far a turned picture reaches past its extent on the left and right (x), above and below (y) */
export interface TurnOverhang {
  x: number
  y: number
}

/**
 * Word turns a picture about the centre of its unrotated wp:extent and keeps
 * the text off the upright box the turned picture covers. A side that box
 * draws in on (a landscape picture stood on end) counts negative.
 */
export function turnOverhangPx(
  widthPx: number,
  heightPx: number,
  rotDeg: number | null | undefined,
): TurnOverhang {
  const rot = Math.round(Number(rotDeg ?? 0))
  if (!rot || !(widthPx > 0) || !(heightPx > 0)) return { x: 0, y: 0 }
  const box = turnedBoxOf(widthPx, heightPx, rot)
  return { x: (box.w - widthPx) / 2, y: (box.h - heightPx) / 2 }
}

export const overhangs = (over: TurnOverhang): boolean => over.x !== 0 || over.y !== 0

/**
 * Half the side difference of a box turned a quarter: it reaches that far past
 * its extent above and below and draws in as much left and right (0 for
 * anything but 90°/270°).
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

/** margins that grow an in-flow picture's layout box to the box it covers once turned */
export function turnMarginCss(over: TurnOverhang): string {
  return overhangs(over) ? `margin:${over.y.toFixed(1)}px ${over.x.toFixed(1)}px` : ''
}

/** what a turn is told by: the size the file gives and the angle (flips mirror the picture in place) */
export interface PictureTurn {
  widthPx?: number | null
  heightPx?: number | null
  rotDeg?: number | null
  flipH?: boolean | null
  flipV?: boolean | null
}

/** a picture drawn turned in a line or on a line of its own, with the room the box it then covers needs */
export function pictureTurnDecls(turn: PictureTurn): string[] {
  const xf = pictureTransformFns(turn.rotDeg, turn.flipH, turn.flipV)
  if (!xf.length) return []
  const margin = turnMarginCss(turnOverhangPx(turn.widthPx ?? 0, turn.heightPx ?? 0, turn.rotDeg))
  return [`transform:${xf.join(' ')}`, ...(margin ? [margin] : [])]
}

/** `name:value` declarations as a style object (the header / footer strips are drawn through React too) */
export function declsStyle(decls: readonly string[]): Record<string, string> {
  return Object.fromEntries(
    decls.map((decl) => {
      const at = decl.indexOf(':')
      const name = decl.slice(0, at).replace(/-(\w)/g, (_, ch: string) => ch.toUpperCase())
      return [name, decl.slice(at + 1)]
    }),
  )
}

/** the height a turned picture takes in its line: that of the box it covers */
export function turnedHeightPx(turn: PictureTurn): number {
  const h = turn.heightPx ?? 0
  return h + 2 * turnOverhangPx(turn.widthPx ?? 0, h, turn.rotDeg).y
}

/** the width a turned picture takes in its line: that of the box it covers */
export function turnedWidthPx(turn: PictureTurn): number {
  const w = turn.widthPx ?? 0
  return w + 2 * turnOverhangPx(w, turn.heightPx ?? 0, turn.rotDeg).x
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
  /** a turn other than by quarters under an upright frame around the whole of it */
  obliqueDeg: number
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
    obliqueDeg: frame === 'bounds' && rot % 90 !== 0 ? rot : 0,
    flipH: turned && !!flips.flipH,
    flipV: turned && !!flips.flipV,
  }
}

/** a size along the frame's sides as one along the picture's, and back */
export function acrossAxes(axes: HandleAxes, size: BoxSize): BoxSize {
  return axes.swap ? { w: size.h, h: size.w } : size
}

/** the upright box a picture of `size` covers in a 'bounds' frame, else its size along the frame's sides */
export function frameSize(axes: HandleAxes, size: BoxSize): BoxSize {
  return axes.obliqueDeg ? turnedBoxOf(size.w, size.h, axes.obliqueDeg) : acrossAxes(axes, size)
}

/** the picture's size when its frame, `start` large, was dragged to `framed`; a corner keeps the proportions */
export function sizeFromFrame(
  axes: HandleAxes,
  start: BoxSize,
  framed: BoxSize,
  corner: boolean,
): BoxSize {
  if (!axes.obliqueDeg) return acrossAxes(axes, framed)
  const from = frameSize(axes, start)
  if (corner) return { w: (start.w * framed.w) / from.w, h: (start.h * framed.w) / from.w }
  return {
    w: Math.max(12, start.w + framed.w - from.w),
    h: Math.max(12, start.h + framed.h - from.h),
  }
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
 * side across from the handle stays put, or the centre does (`aboutCentre`),
 * and the picture turns about its centre.
 */
export function extentShiftPx(
  axes: HandleAxes,
  sides: HandleSides,
  start: BoxSize,
  next: BoxSize,
  aboutCentre = false,
): { x: number; y: number } {
  if (aboutCentre) return { x: (start.w - next.w) / 2, y: (start.h - next.h) / 2 }
  const from = frameSize(axes, start)
  const to = frameSize(axes, next)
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
/**
 * Same footprint growth for a box that already carries positioning margins
 * (`;`-separated declarations): each side's overhang folds into the
 * declared value instead of replacing it, so posOffset lifts and indents survive.
 */
export function foldTurnMargins(over: TurnOverhang, declarations: string): string {
  const decls = declarations.split(';').filter(Boolean)
  if (!overhangs(over)) return decls.join(';')
  const rest: string[] = []
  const margins: Record<string, string> = {}
  for (const decl of decls) {
    const m = /^margin-(top|right|bottom|left):(.+)$/.exec(decl.trim())
    if (m) margins[m[1]] = m[2].trim()
    else rest.push(decl)
  }
  for (const side of SIDES) {
    const add = side === 'top' || side === 'bottom' ? over.y : over.x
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
  if (l + r >= 1 || t + b >= 1) return DRAWS_NOTHING
  const pct = (v: number) => `${Number((v * 100).toFixed(3))}%`
  // the window is stretched over the extent, also where the host's pictures keep their proportions
  return [`object-view-box:inset(${pct(t)} ${pct(r)} ${pct(b)} ${pct(l)})`, 'object-fit:fill']
}

type PictureRect = { l: number; t: number; r: number; b: number }

/**
 * Where the whole picture lies against a W x H window showing a part of it:
 * a crop (a:srcRect) shows that slice of the source over the window, a fill
 * placement (a:fillRect) lays the source into the inset (negative: bleeding)
 * part of it. The crop wins when the file gives both.
 */
export function pictureWindowBox(
  crop: PictureRect | null | undefined,
  fillRect: PictureRect | null | undefined,
  W: number,
  H: number,
): { sw: number; sh: number; dx: number; dy: number } | null {
  if (crop) {
    const span = (a: number, b: number) => Math.max(0.01, 1 - a - b)
    const sw = W / span(crop.l, crop.r)
    const sh = H / span(crop.t, crop.b)
    return { sw, sh, dx: -crop.l * sw, dy: -crop.t * sh }
  }
  if (!fillRect) return null
  return {
    sw: W * (1 - fillRect.l - fillRect.r),
    sh: H * (1 - fillRect.t - fillRect.b),
    dx: fillRect.l * W,
    dy: fillRect.t * H,
  }
}

const DRAWS_NOTHING = ['object-fit:none', 'object-position:-100000px -100000px']

/** the fill placement of a picture in a line of text as declarations of its <img> (see pictureWindowBox) */
function runPictureFillDecls(fillRect: PictureRect | null | undefined): string[] {
  const box = pictureWindowBox(null, fillRect, 1, 1)
  if (!box) return []
  const { sw, sh, dx, dy } = box
  if (!(sw > 0) || !(sh > 0)) return DRAWS_NOTHING
  const pct = (v: number) => `${Number((v * 100).toFixed(3))}%`
  const inset = [-dy / sh, (sw + dx - 1) / sw, (sh + dy - 1) / sh, -dx / sw]
  return [`object-view-box:inset(${inset.map(pct).join(' ')})`, 'object-fit:fill']
}

/** what a picture in a line of text paints inside its box: the file's crop or fill placement, and its recolor */
export interface RunPicturePaint {
  xml?: string | null
  layers?: unknown
  fillRect?: PictureRect | null
  effects?: ImageEffects | null
}

/** runPictureCropDecls plus the fill placement (where the file does not crop) and the recolor filter */
export function runPicturePaintDecls(image: RunPicturePaint): string[] {
  if (image.layers) return []
  const crop = runPictureCropDecls(image)
  const filter = pictureFilterCss(image.effects)
  return [
    ...(crop.length ? crop : runPictureFillDecls(image.fillRect)),
    ...(filter ? [filter] : []),
  ]
}

/** runPicturePaintDecls as a style object (the header / footer strips are drawn through React too) */
export function runPicturePaintStyle(image: RunPicturePaint): Record<string, string> {
  return declsStyle(runPicturePaintDecls(image))
}

/**
 * CSS filter pair for the affine map y = slope * (x + offset - 0.5) + 0.5.
 * contrast() pivots at 0.5 and brightness() at 0, so the two compose to any
 * such line; the order is chosen so the intermediate value never clips.
 */
function affineFilterCss(slope: number, offset: number): string[] {
  if (offset >= 0) {
    const m = 1 + 2 * slope * offset
    return [`contrast(${(slope / m).toFixed(4)})`, `brightness(${m.toFixed(4)})`]
  }
  const k = slope * (1 - 2 * offset)
  return [`brightness(${(1 / (1 - 2 * offset)).toFixed(4)})`, `contrast(${k.toFixed(4)})`]
}

const hexChannels = (hex: string): number[] =>
  [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)

/** luminance spread from the first colour (black) to the second (white), as a filter the page needs no element for */
function duotoneFilterCss([dark, light]: [string, string]): string {
  const from = hexChannels(dark)
  const to = hexChannels(light)
  const luma = '.2126 .7152 .0722 0 0 '
  const funcs = ['R', 'G', 'B']
    .map(
      (c, i) =>
        `<feFunc${c} type="table" tableValues="${from[i]!.toFixed(4)} ${to[i]!.toFixed(4)}"/>`,
    )
    .join('')
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg"><filter id="d" color-interpolation-filters="sRGB">' +
    `<feColorMatrix values="${luma.repeat(3)}0 0 0 1 0"/>` +
    `<feComponentTransfer>${funcs}</feComponentTransfer></filter></svg>`
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}#d")`
}

/** a:lum / a:grayscl / a:biLevel / a:duotone → `filter:` declaration ('' when none) */
export function pictureFilterCss(fx: ImageEffects | null | undefined): string {
  if (!fx) return ''
  const fns: string[] = []
  if (fx.grayscale || fx.biLevelThresh !== undefined) fns.push('grayscale(1)')
  if (fx.bright || fx.contrast) {
    // Word: contrast scales about mid-grey by (1 + c), brightness then adds b
    // (measured against Word's rendering of bright/contrast +40%)
    const slope = Math.max(0.01, 1 + Math.max(-1, Math.min(1, fx.contrast ?? 0)))
    const bright = Math.max(-1, Math.min(1, fx.bright ?? 0))
    fns.push(...affineFilterCss(slope, bright / slope))
  }
  if (fx.biLevelThresh !== undefined) {
    fns.push(...affineFilterCss(1000, 0.5 - Math.max(0, Math.min(1, fx.biLevelThresh))))
  }
  if (fx.duotone?.every((c) => /^#[0-9a-f]{6}$/i.test(c))) fns.push(duotoneFilterCss(fx.duotone))
  return fns.length ? `filter:${fns.join(' ')}` : ''
}

function edge(start: number, size: number): string {
  const free = 1 - size
  return Math.abs(free) < 1e-6 ? '0%' : `${((start / free) * 100).toFixed(2)}%`
}

/** A CSS transform as the moves it starts with and the rest: a turn put between them is about where the picture stands. */
export function splitTransform(transform: string): { translate: string; rest: string } {
  let at = 0
  while (/^\s*translate/.test(transform.slice(at))) {
    let depth = 0
    let end = transform.indexOf('(', at)
    if (end < 0) break
    do {
      if (transform[end] === '(') depth++
      else if (transform[end] === ')') depth--
      end++
    } while (depth > 0 && end < transform.length)
    at = end
  }
  return { translate: transform.slice(0, at).trim(), rest: transform.slice(at).trim() }
}
