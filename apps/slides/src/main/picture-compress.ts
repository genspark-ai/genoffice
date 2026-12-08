/** Compress Pictures: what to cut away and how far to scale one picture down. */
import { crc32 } from 'node:zlib'
import {
  ownBackgroundPicture,
  ownPictureFill,
  type GroupElement,
  type PictureElement,
  type Slide,
  type SlideElement,
  type SlideSize,
} from '@genoffice/pptx-engine'

export interface CompressPlan {
  /** source pixels kept, when cropped areas are deleted */
  crop?: { x: number; y: number; width: number; height: number }
  /** the pixel size the kept area is scaled to */
  size: { width: number; height: number }
}

type SrcRect = { l: number; t: number; r: number; b: number }

/**
 * `ppi` null keeps the resolution. A crop that reaches outside the image (a
 * negative side) is left as it is: there is nothing to delete past the edge.
 * `exact` scales each side to the frame on its own, as PowerPoint does for a
 * background. null when the picture would come out the same.
 */
export function compressPlan(
  natural: { width: number; height: number },
  frameEmu: { cx: number; cy: number },
  srcRect: SrcRect | undefined,
  ppi: number | null,
  deleteCropped: boolean,
  exact = false,
): CompressPlan | null {
  const { width, height } = natural
  if (width <= 0 || height <= 0) return null
  const sr = srcRect ?? { l: 0, t: 0, r: 0, b: 0 }
  const cropped = sr.l > 0 || sr.t > 0 || sr.r > 0 || sr.b > 0
  const inside = sr.l >= 0 && sr.t >= 0 && sr.r >= 0 && sr.b >= 0
  const cut = deleteCropped && cropped && inside
  const x = cut ? Math.min(width - 1, Math.round(sr.l * width)) : 0
  const y = cut ? Math.min(height - 1, Math.round(sr.t * height)) : 0
  // rounded on its own, the far edge could land a pixel past the image
  const keptW = cut
    ? Math.max(1, Math.min(width - x, Math.round(width * (1 - sr.l - sr.r))))
    : width
  const keptH = cut
    ? Math.max(1, Math.min(height - y, Math.round(height * (1 - sr.t - sr.b))))
    : height
  // the frame shows the visible part of the image, whether or not the rest is kept
  const shownW = Math.max(1, width * (1 - sr.l - sr.r))
  const shownH = Math.max(1, height * (1 - sr.t - sr.b))
  // PowerPoint scales by the resolution the picture has now as a whole number: 1600 rows on
  // a 7.5 in page are 213 ppi, so 96 ppi keeps 721 of them and not 720
  const factor = (shown: number, emu: number): number =>
    ppi ? (emu > 0 ? ppi / Math.max(1, Math.round((shown * 914400) / emu)) : 0) : 1
  // a picture stretched one way keeps the resolution on the side that needs more
  const kx = factor(shownW, frameEmu.cx)
  const ky = factor(shownH, frameEmu.cy)
  const scale = Math.min(1, Math.max(kx, ky))
  // a few percent smaller is not worth the resampling loss
  const shrink = scale < 0.95
  if (!cut && !shrink) return null
  const side = (kept: number, own: number): number =>
    Math.max(1, Math.round(kept * (shrink ? (exact ? own : scale) : 1)))
  return {
    ...(cut ? { crop: { x, y, width: keptW, height: keptH } } : {}),
    size: { width: side(keptW, kx), height: side(keptH, ky) },
  }
}

/** The JPEG quality PowerPoint's saved files read as, per resolution; null is its High Fidelity. */
export const jpegQuality = (ppi: number | null, original?: boolean): number =>
  original ? 100 : ppi === null ? 90 : ppi >= 220 ? 96 : 93

/** PowerPoint rewrites an opaque PNG as a JPEG at these two resolutions and keeps it a PNG at the others. */
const PNG_TO_JPEG_PPI = [150, 220]

export interface CompressTarget {
  /** a picture, or the shape a picture fills; none for the page's background */
  el?: SlideElement
  /** the picture is the shape's fill or the background, with the crop written on the fill */
  fill?: { srcRect?: SrcRect }
  /** a tiled fill's scale: it is shown at the image's pixels x scale / its dpi, whatever the shape */
  tile?: { sx: number; sy: number }
  /** the top-level group the picture is a member of, at any depth */
  groupId?: string
  /** the size the picture is shown at on the slide (EMU), group scaling applied */
  frame: { cx: number; cy: number }
}

/**
 * The pictures Compress Pictures reaches, members of groups included, and the pictures
 * that fill shapes. `only` limits it to those elements; a group named there brings
 * every picture inside it.
 */
export function compressTargets(elements: SlideElement[], only?: string[]): CompressTarget[] {
  const out: CompressTarget[] = []
  const walk = (
    els: SlideElement[],
    groupId: string | undefined,
    sx: number,
    sy: number,
    picked: boolean,
  ): void => {
    for (const el of els) {
      const mine = picked || !only || only.includes(el.id)
      if (el.type === 'group') {
        const grp = el as GroupElement
        const ext = grp.transform.offset
        const ch = grp.childOffset
        walk(
          grp.children,
          groupId ?? grp.id,
          sx * (ch && ch.cx > 0 ? ext.cx / ch.cx : 1),
          sy * (ch && ch.cy > 0 ? ext.cy / ch.cy : 1),
          mine,
        )
      } else if (el.type === 'picture' && mine && !el.media && !el.model3d) {
        const { cx, cy } = el.transform.offset
        out.push({ el, ...(groupId ? { groupId } : {}), frame: { cx: cx * sx, cy: cy * sy } })
      } else if ((el.type === 'shape' || el.type === 'text') && mine && el.fill?.type === 'image') {
        const fill = ownPictureFill({ elements }, el.id, groupId)
        if (!fill) continue
        const { cx, cy } = el.transform.offset
        const inset = el.fill.fillRect ?? { l: 0, t: 0, r: 0, b: 0 }
        out.push({
          el,
          fill,
          ...tileOf(el.fill),
          ...(groupId ? { groupId } : {}),
          frame: {
            cx: cx * sx * Math.max(0, 1 - inset.l - inset.r),
            cy: cy * sy * Math.max(0, 1 - inset.t - inset.b),
          },
        })
      }
    }
  }
  walk(elements, undefined, 1, 1, false)
  return out
}

function tileOf(fill: Slide['background']): Pick<CompressTarget, 'tile'> {
  if (fill?.type !== 'image' || fill.mode !== 'tile') return {}
  return { tile: { sx: fill.tile?.sx ?? 1, sy: fill.tile?.sy ?? 1 } }
}

/** The page's own background picture, shown over the whole page. */
export function backgroundTarget(
  page: Partial<Pick<Slide, 'bodyPrefix' | 'background'>>,
  size: SlideSize,
): CompressTarget | null {
  if (page.bodyPrefix === undefined) return null
  const fill = ownBackgroundPicture({ bodyPrefix: page.bodyPrefix, background: page.background })
  if (!fill || page.background?.type !== 'image') return null
  const inset = page.background.fillRect ?? { l: 0, t: 0, r: 0, b: 0 }
  return {
    fill,
    ...tileOf(page.background),
    frame: {
      cx: size.cx * Math.max(0, 1 - inset.l - inset.r),
      cy: size.cy * Math.max(0, 1 - inset.t - inset.b),
    },
  }
}

type Size = { width: number; height: number }

/** Reads and resamples one image; the app's is Electron's, tests bring their own. */
export interface CompressCodec {
  size(bytes: Uint8Array): Size | null
  /** the resolution the image declares, which a tile is laid out by */
  dpi?(bytes: Uint8Array): { x: number; y: number } | undefined
  /** no pixel of the image is see-through; without it a PNG always stays a PNG */
  opaque?(bytes: Uint8Array): boolean
  /** a JPEG at `quality`, or a PNG for null */
  render(bytes: Uint8Array, plan: CompressPlan, quality: number | null): Uint8Array
}

export type CompressOp = {
  op: 'replacePicture'
  target: { slide: number; el?: string } | { part: string; el?: string }
  bytes: Uint8Array
  ext: string
  group?: string
  fill?: true
  background?: true
  keepSrcRect?: true
  keepEffects?: true
  layerBytes?: Uint8Array
  layerExt?: string
}

const rasterExt = (path: string): 'jpeg' | 'png' | null => {
  const ext = path.split('.').pop()!.toLowerCase()
  return ext === 'jpg' || ext === 'jpeg' ? 'jpeg' : ext === 'png' ? 'png' : null
}

const sameCrop = (a: SrcRect | undefined, b: SrcRect | undefined): boolean =>
  (['l', 't', 'r', 'b'] as const).every((k) => Math.abs((a?.[k] ?? 0) - (b?.[k] ?? 0)) < 1e-6)

/** `plan`, made for an image of `from`, on the same picture stored at another pixel size */
function planFor(plan: CompressPlan, from: Size, to: Size): CompressPlan {
  const fx = to.width / from.width
  const fy = to.height / from.height
  const kept = plan.crop ?? { x: 0, y: 0, ...from }
  const kx = Math.min(1, plan.size.width / kept.width)
  const ky = Math.min(1, plan.size.height / kept.height)
  const x = Math.min(to.width - 1, Math.round(kept.x * fx))
  const y = Math.min(to.height - 1, Math.round(kept.y * fy))
  const width = Math.max(1, Math.min(to.width - x, Math.round(kept.width * fx)))
  const height = Math.max(1, Math.min(to.height - y, Math.round(kept.height * fy)))
  return {
    ...(plan.crop ? { crop: { x, y, width, height } } : {}),
    size: {
      width: Math.max(1, Math.round(width * kx)),
      height: Math.max(1, Math.round(height * ky)),
    },
  }
}

type User = CompressTarget & {
  page: number
  mediaRef: string
  srcRect?: SrcRect
  /** the picture's own layer and effects; a fill has none */
  pic?: PictureElement
  /** a colour of the image is shown as transparent, which holds only for the exact pixels */
  keyed?: boolean
}

const JFIF = [0x4a, 0x46, 0x49, 0x46, 0]

/**
 * `bytes` declaring `dpi` as its resolution, in a JPEG's JFIF header or a PNG's pHYs
 * chunk. PowerPoint stamps a compressed picture with the resolution chosen, and a tile
 * is laid out by it.
 */
export function withDpi(bytes: Uint8Array, dpi: number): Uint8Array {
  const b = bytes
  if (b[0] === 0xff && b[1] === 0xd8) {
    const density = [1, dpi >> 8, dpi & 255, dpi >> 8, dpi & 255]
    const has = b[2] === 0xff && b[3] === 0xe0 && JFIF.every((c, i) => b[6 + i] === c)
    if (has) {
      const out = b.slice()
      out.set(density, 13)
      return out
    }
    const out = new Uint8Array(b.length + 18)
    out.set([0xff, 0xd8, 0xff, 0xe0, 0, 16, ...JFIF, 1, 1, ...density, 0, 0])
    out.set(b.subarray(2), 20)
    return out
  }
  const png = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]
  if (b.length < 33 || !png.every((c, i) => b[i] === c)) return bytes
  const view = new DataView(b.buffer, b.byteOffset, b.byteLength)
  const kept: Uint8Array[] = [b.subarray(0, 33)]
  const phys = new Uint8Array(21)
  const out = new DataView(phys.buffer)
  out.setUint32(0, 9)
  phys.set([0x70, 0x48, 0x59, 0x73], 4)
  const perMetre = Math.round(dpi / 0.0254)
  out.setUint32(8, perMetre)
  out.setUint32(12, perMetre)
  phys[16] = 1
  out.setUint32(17, crc32(phys.subarray(4, 17)))
  kept.push(phys)
  for (let o = 33; o + 12 <= b.length;) {
    const end = Math.min(b.length, o + 12 + view.getUint32(o))
    if (view.getUint32(o + 4) === 0x49444154) {
      kept.push(b.subarray(o))
      break
    }
    if (view.getUint32(o + 4) !== 0x70485973) kept.push(b.subarray(o, end))
    o = end
  }
  const made = new Uint8Array(kept.reduce((n, k) => n + k.length, 0))
  kept.reduce((at, k) => (made.set(k, at), at + k.length), 0)
  return made
}

/** PowerPoint lays a tile of an image that declares no resolution out at this one */
const TILE_DPI = { x: 144, y: 144 }

const frameOf = (u: User, natural: Size, dpi: { x: number; y: number }) => {
  if (!u.tile) return u.frame
  const sr = u.srcRect ?? { l: 0, t: 0, r: 0, b: 0 }
  return {
    cx: ((natural.width * (1 - sr.l - sr.r) * u.tile.sx) / dpi.x) * 914400,
    cy: ((natural.height * (1 - sr.t - sr.b) * u.tile.sy) / dpi.y) * 914400,
  }
}

/**
 * The picture swaps of one Compress Pictures run. `pages` are the slides, then (for
 * the whole file) the layouts and masters, each with its `part`; with `pageSize` the
 * whole file takes each page's own background picture too. A part several
 * pictures show is resampled once, for the largest of them, and stays one part: its
 * cropped areas go only when every one of them crops it the same way, and never when
 * one of them is a shape's fill, whose crop stays as written. A picture with image
 * effects takes the same cut on the picture the effects are worked out from; a layer
 * this app cannot read is left whole, so nothing is cut from the picture above it.
 */
export function compressOps(
  pages: ReadonlyArray<
    { elements: SlideElement[]; part?: string } & Partial<Pick<Slide, 'bodyPrefix' | 'background'>>
  >,
  read: (path: string) => Uint8Array | null | undefined,
  choice: {
    slideIndex: number
    sourceIds?: string[]
    ppi: number | null
    deleteCropped: boolean
    original?: boolean
    pageSize?: SlideSize
  },
  codec: CompressCodec,
): { ops: CompressOp[]; before: number; after: number } {
  const shared = new Map<string, User[]>()
  pages.forEach((page, index) => {
    if (choice.sourceIds && index !== choice.slideIndex) return
    const bg = !choice.sourceIds && choice.pageSize ? backgroundTarget(page, choice.pageSize) : null
    for (const t of [...(bg ? [bg] : []), ...compressTargets(page.elements, choice.sourceIds)]) {
      const pic = t.el?.type === 'picture' ? t.el : undefined
      const fill = pic
        ? undefined
        : t.el
          ? (t.el as { fill?: Slide['background'] }).fill
          : page.background
      const mediaRef = pic ? pic.mediaRef : fill?.type === 'image' ? fill.mediaRef : undefined
      if (!mediaRef || !rasterExt(mediaRef)) continue
      const srcRect = pic ? pic.srcRect : t.fill?.srcRect
      const keyed = !!(pic ?? (fill?.type === 'image' ? fill : undefined))?.clrChange
      const key = `${mediaRef}\n${pic?.layerRef ?? ''}`
      shared.set(key, [
        ...(shared.get(key) ?? []),
        {
          ...t,
          page: index,
          mediaRef,
          ...(srcRect ? { srcRect } : {}),
          ...(pic ? { pic } : {}),
          ...(keyed ? { keyed } : {}),
        },
      ])
    }
  })
  const ops: CompressOp[] = []
  let before = 0
  let after = 0
  for (const users of shared.values()) {
    const first = users[0]!
    const el: Pick<PictureElement, 'mediaRef' | 'layerRef' | 'layerBurnt'> = first.pic ?? {
      mediaRef: first.mediaRef,
    }
    const kind = rasterExt(el.mediaRef)!
    const layerKind = el.layerRef ? rasterExt(el.layerRef) : null
    const bytes = read(el.mediaRef)
    const natural = bytes && codec.size(bytes)
    if (!bytes || !natural) continue
    const cut =
      choice.deleteCropped &&
      users.every((u) => !u.fill && sameCrop(u.srcRect, first.srcRect)) &&
      (!el.layerRef || !!layerKind)
    const dpi = codec.dpi?.(bytes) ?? TILE_DPI
    const plans = users.map((u) =>
      compressPlan(natural, frameOf(u, natural, dpi), u.srcRect, choice.ppi, cut, !u.el && !u.tile),
    )
    // one of them needs the image as it is
    if (plans.some((p) => !p)) continue
    const widest = (plans as CompressPlan[]).reduce((a, b) => (b.size.width > a.size.width ? b : a))
    // a background is scaled on each side: a picture sharing its part keeps the rows it needs
    const height = Math.max(...(plans as CompressPlan[]).map((p) => p.size.height))
    const plan = { ...widest, size: { width: widest.size.width, height } }
    const quality = jpegQuality(choice.ppi, choice.original)
    const toJpeg =
      kind === 'png' &&
      PNG_TO_JPEG_PPI.includes(choice.ppi ?? 0) &&
      !users.some((u) => u.keyed) &&
      codec.opaque?.(bytes) === true
    const rendered = codec.render(bytes, plan, kind === 'jpeg' || toJpeg ? quality : null)
    const out = choice.ppi ? withDpi(rendered, choice.ppi) : rendered
    // a resample that does not make the part smaller is not worth its loss
    if (!plan.crop && out.length >= bytes.length) continue
    let layer: { bytes: Uint8Array; ext: string } | undefined
    if (el.layerRef && layerKind) {
      const layerBytes = read(el.layerRef)
      const layerSize = layerBytes && codec.size(layerBytes)
      if (!layerBytes || !layerSize) {
        // cut above a layer that stays whole, the two would no longer be one picture
        if (plan.crop) continue
      } else {
        const made = codec.render(
          layerBytes,
          planFor(plan, natural, layerSize),
          layerKind === 'jpeg' ? quality : null,
        )
        if (plan.crop || made.length < layerBytes.length) {
          layer = { bytes: made, ext: el.layerRef.split('.').pop()!.toLowerCase() }
          before += layerBytes.length
          after += made.length
        }
      }
    }
    before += bytes.length
    after += out.length
    for (const u of users) {
      const part = pages[u.page]!.part
      // each picture's own: one sharing the part with a fill may be the only one with effects
      const effects = !!u.pic?.layerRef || !!u.pic?.layerBurnt
      const at = u.el ? { el: u.el.id } : {}
      ops.push({
        op: 'replacePicture',
        target: part ? { part, ...at } : { slide: u.page, ...at },
        bytes: out,
        ext: toJpeg ? 'jpeg' : el.mediaRef.split('.').pop()!.toLowerCase(),
        ...(u.groupId ? { group: u.groupId } : {}),
        ...(u.fill
          ? u.el
            ? { fill: true as const }
            : { background: true as const }
          : {
              ...(plan.crop ? {} : { keepSrcRect: true as const }),
              ...(layer
                ? { layerBytes: layer.bytes, layerExt: layer.ext }
                : effects
                  ? { keepEffects: true as const }
                  : {}),
            }),
      })
    }
  }
  return { ops, before, after }
}
