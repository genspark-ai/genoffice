/**
 * Picture Format actions that reach every picture of the selection, pictures
 * inside groups included: recolor, corrections, image effects, crop commands.
 */
import type {
  GroupRenderNode,
  PictureRenderNode,
  RenderNode,
  RenderSlide,
} from '@genoffice/pptx-render'
import type { ElementTarget, PictureFormatPatch, PictureImageEffects } from '../shared/ipc'
import type { ActionCtx } from './action-context'
import { frameChange, reframedBox, type Matrix } from './crop-frame'
import { findMember, groupsMatrix, memberAtPlace, memberPlace } from './group-members'
import { editCommitted, flushActiveEdit } from './active-edit'
import { FIT_WIDTH } from './app-constants'
import { t } from './i18n/locale'
import { isInkNode } from './ink'
import { encodeRendered, imageDataUrl, loadImage, renderImageEffects } from './picture-effects'
import { setPicturePreview } from './picture-preview'
import { selectionTargets } from './selection-targets'

export const takesPictureFormat = (node: RenderNode): boolean =>
  node.type === 'picture' && !node.model3d && !node.ole && !isInkNode(node)

type Ctx = Pick<ActionCtx, 'selectedIds' | 'findNodeCtx' | 'slide'>

export const pictureTargets = (ctx: Pick<Ctx, 'selectedIds' | 'findNodeCtx'>): ElementTarget[] =>
  selectionTargets(ctx, takesPictureFormat)

/** What Compress Pictures takes from a selection: a picture, or a shape a picture fills */
export const takesCompress = (node: RenderNode): boolean =>
  takesPictureFormat(node) ||
  ((node.type === 'shape' || node.type === 'text') && node.fill?.kind === 'image')

export const compressTargets = (ctx: Pick<Ctx, 'selectedIds' | 'findNodeCtx'>): ElementTarget[] =>
  selectionTargets(ctx, takesCompress)

/** The render node of a target: on the slide, or inside its group at any depth */
export function pictureNode(
  slide: RenderSlide | undefined,
  target: ElementTarget,
): PictureRenderNode | null {
  const walk = (nodes: RenderNode[]): RenderNode | null => {
    for (const n of nodes) {
      if (n.sourceId === target.sourceId) return n
      const below = n.type === 'group' ? walk((n as GroupRenderNode).children) : null
      if (below) return below
    }
    return null
  }
  const top = target.groupId
    ? slide?.nodes.find((n) => n.sourceId === target.groupId)
    : slide?.nodes.find((n) => n.sourceId === target.sourceId)
  const found =
    top?.type === 'group' && target.groupId ? walk((top as GroupRenderNode).children) : top
  return found?.type === 'picture' ? (found as PictureRenderNode) : null
}

/** where each selected object sits, so the selection survives the slide being reparsed */
function selectionPaths(ctx: ActionCtx): number[][] {
  const nodes = ctx.slide?.nodes ?? []
  const entered = ctx.enteredGroupId
    ? nodes.findIndex((n) => n.sourceId === ctx.enteredGroupId)
    : -1
  return ctx.selectedIds.flatMap((id) => {
    const top = nodes.findIndex((n) => n.sourceId === id)
    if (top >= 0) return [[top]]
    const place = ctx.enteredGroupNode ? memberPlace(ctx.enteredGroupNode, id) : null
    return entered >= 0 && place ? [[entered, ...place]] : []
  })
}

function reselect(ctx: ActionCtx, slide: RenderSlide, paths: number[][]): void {
  const entered = paths.find((p) => p.length > 1)
  if (ctx.enteredGroupId) ctx.setEnteredGroupId(entered ? slide.nodes[entered[0]!]!.sourceId : null)
  ctx.setSelectedIds(
    paths.flatMap((p) => {
      const node = memberAtPlace(slide.nodes[p[0]!], p.slice(1))
      return node ? [node.sourceId] : []
    }),
  )
}

/**
 * Inside an entered group an edit gives the members new ids: this remembers where the
 * selection sits and puts it back on the slide that comes back, group still entered.
 */
export function memberSelectionKeeper(ctx: ActionCtx): (slide: RenderSlide) => void {
  const paths = ctx.enteredGroupId ? selectionPaths(ctx) : null
  return (slide) => {
    if (paths) reselect(ctx, slide, paths)
  }
}

type Baked = { base64: string; ext: string }
type PerTarget = { baked?: Baked; imageEffects?: PictureImageEffects | null }

/**
 * One pick on every picture of the selection. The slide is reparsed, so the
 * objects come back under new ids and the selection is found back by position.
 * A crop in progress is left only when the pick changed something.
 */
export async function formatSelectedPictures(
  ctx: () => ActionCtx,
  patch: PictureFormatPatch,
  opts: {
    sizeFromImage?: boolean
    /** what this picture takes on top of `patch`; null leaves the picture out */
    each?: (target: ElementTarget) => Promise<PerTarget | null>
  } = {},
): Promise<boolean> {
  // one at a time: each pick gives the pictures new ids, which a pick sent meanwhile would miss
  const before = formatQueue
  const queued = formatsInFlight++ > 0
  let release!: () => void
  formatQueue = new Promise<void>((resolve) => (release = resolve))
  await before
  try {
    // behind another pick: wait for the slide it applied to reach the context
    if (queued)
      await new Promise<void>((resolve) => {
        const timer = window.setTimeout(resolve, 60)
        requestAnimationFrame(() => {
          window.clearTimeout(timer)
          resolve()
        })
      })
    return await formatNow(ctx, patch, opts)
  } finally {
    formatsInFlight--
    release()
  }
}

let formatsInFlight = 0
let formatQueue: Promise<void> = Promise.resolve()

async function formatNow(
  ctx: () => ActionCtx,
  patch: PictureFormatPatch,
  opts: {
    sizeFromImage?: boolean
    each?: (target: ElementTarget) => Promise<PerTarget | null>
  },
): Promise<boolean> {
  await flushActiveEdit(ctx())
  await editCommitted(ctx())
  const now = ctx()
  const targets = pictureTargets(now)
  const own = opts.each ? await Promise.all(targets.map(opts.each)) : []
  const sent = targets.flatMap((target, i) =>
    opts.each ? (own[i] ? [{ ...target, ...own[i] }] : []) : [target],
  )
  if (!sent.length) return false
  const paths = selectionPaths(now)
  const r = await window.slidesApi.formatPicture({
    slideIndex: now.current,
    sourceId: sent[0]!.sourceId,
    targets: sent,
    patch,
    ...(opts.sizeFromImage ? { sizeFromImage: true } : {}),
  })
  if (!r) return false
  const cropping = !!now.cropTarget
  if (cropping) now.setCropTarget(null)
  now.applySlide(now.current, r.slide)
  reselect(now, r.slide, paths)
  now.setDirty(true)
  // the crop held the picture's old id: it opens again on the picture as it is now
  if (cropping)
    requestAnimationFrame(
      () => void import('./picture-edit-actions').then((m) => m.startCrop(ctx())),
    )
  return true
}

interface EffectBase {
  image: HTMLImageElement
  ext: string
  effects: PictureImageEffects | null
}

/** The image a picture's effects are applied to: its layer, or the picture itself when it has none */
export async function loadEffectBase(
  slideIndex: number,
  target: ElementTarget,
): Promise<EffectBase | null> {
  const src = await window.slidesApi.pictureEffectSource({ slideIndex, ...target })
  if (!src) return null
  const image = await loadImage(imageDataUrl(src.base64, src.ext))
  return image ? { image, ext: src.ext, effects: src.effects } : null
}

export const mergeEffects = (
  now: PictureImageEffects | null,
  change: Omit<PictureImageEffects, 'artistic'> & {
    artistic?: PictureImageEffects['artistic'] | null
  },
): PictureImageEffects => {
  const { artistic, ...rest } = { ...(now ?? {}), ...change }
  return { ...rest, ...(artistic ? { artistic } : {}) }
}

/** Color Saturation, Color Tone, Artistic Effects: each picture keeps its other effects */
export async function setImageEffects(
  ctx: () => ActionCtx,
  change: Parameters<typeof mergeEffects>[1],
): Promise<void> {
  setPicturePreview(null)
  const slideIndex = ctx().current
  let readable = 0
  await formatSelectedPictures(
    ctx,
    {},
    {
      each: async (target) => {
        const base = await loadEffectBase(slideIndex, target)
        if (!base) return null
        readable++
        const imageEffects = mergeEffects(base.effects, change)
        return {
          imageEffects,
          baked: encodeRendered(renderImageEffects(base.image, imageEffects), base.ext),
        }
      },
    },
  )
  if (!readable) ctx().setStatus(t('appStatusPictureEffectUnsupported'))
}

const PREVIEW_SIDE = 900
let previewSeq = 0

/** Hovering a gallery cell: the first picture shows the effect on the canvas until the pointer leaves */
export async function previewImageEffects(
  ctx: ActionCtx,
  change: Parameters<typeof mergeEffects>[1] | null,
): Promise<void> {
  const seq = ++previewSeq
  const target = change ? pictureTargets(ctx)[0] : undefined
  if (!target || !change) {
    setPicturePreview(null)
    return
  }
  const base = await loadEffectBase(ctx.current, target)
  if (!base || seq !== previewSeq) return
  setPicturePreview({
    sourceId: target.sourceId,
    image: renderImageEffects(base.image, mergeEffects(base.effects, change), PREVIEW_SIDE),
    key: `preview:${seq}`,
  })
}

type SrcRect = { l: number; t: number; r: number; b: number }
const NO_CROP: SrcRect = { l: 0, t: 0, r: 0, b: 0 }

/**
 * A picture the crop commands act on. A member of the entered group has `groupId`, its box
 * in the px of the group it sits in, and `via`, which takes those to the slide.
 */
export type CropPicture = PictureRenderNode & { groupId?: string; via?: Matrix }

/** A picture that is a member of the entered group, at any depth, however its groups are turned or flipped. */
function memberCropPicture(ctx: ActionCtx, id: string): CropPicture | null {
  const grp = ctx.slide?.nodes.find((n) => n.sourceId === ctx.enteredGroupId)
  const member = grp?.type === 'group' ? findMember(grp, id) : null
  if (!grp || !member || !takesPictureFormat(member.node)) return null
  return {
    ...(member.node as PictureRenderNode),
    groupId: grp.sourceId,
    via: groupsMatrix(member.groups),
  }
}

/** the one picture the crop commands act on: top-level, or a member of the entered group */
export function cropPicture(ctx: ActionCtx): CropPicture | null {
  if (!ctx.slide || ctx.selectedIds.length !== 1) return null
  if (ctx.enteredGroupId) return memberCropPicture(ctx, ctx.selectedIds[0]!)
  const node = ctx.slide.nodes.find((n) => n.sourceId === ctx.selectedIds[0])
  return node && takesPictureFormat(node) ? (node as PictureRenderNode) : null
}

/** Largest centred part of the frame with the ratio w:h, as a crop and the frame it leaves */
export function aspectCrop(
  box: { x: number; y: number; w: number; h: number },
  now: SrcRect | undefined,
  ratio: number,
): { srcRect: SrcRect; box: { x: number; y: number; w: number; h: number } } {
  const sr = now ?? NO_CROP
  const w = box.w / box.h > ratio ? box.h * ratio : box.w
  const h = box.w / box.h > ratio ? box.h : box.w / ratio
  const cutX = ((1 - sr.l - sr.r) * (1 - w / box.w)) / 2
  const cutY = ((1 - sr.t - sr.b) * (1 - h / box.h)) / 2
  return {
    srcRect: { l: sr.l + cutX, r: sr.r + cutX, t: sr.t + cutY, b: sr.b + cutY },
    box: { x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h },
  }
}

/**
 * Fill: the image covers the frame and what does not fit is cropped away.
 * Fit: the whole image shows inside the frame, which stays empty beside it
 * (negative sides). `imageRatio` and `frameRatio` are width over height.
 */
export function fillOrFitCrop(
  kind: 'fill' | 'fit',
  imageRatio: number,
  frameRatio: number,
): SrcRect {
  const wider = imageRatio > frameRatio
  const across = (1 - frameRatio / imageRatio) / 2
  const down = (1 - imageRatio / frameRatio) / 2
  // Fill cuts along the image's longer way; Fit pads (a negative side) along the other
  if ((kind === 'fill') === wider) return { l: across, r: across, t: 0, b: 0 }
  return { l: 0, r: 0, t: down, b: down }
}

/**
 * Auto Crop: the part of the picture that is not its border colour (the colour
 * of its corners, or nothing at all), as a crop. null when no border to trim.
 */
export function contentCrop(px: Uint8ClampedArray, w: number, h: number): SrcRect | null {
  const at = (x: number, y: number) => (y * w + x) * 4
  const corners = [at(0, 0), at(w - 1, 0), at(0, h - 1), at(w - 1, h - 1)]
  const bg = corners[0]!
  const near = (i: number, j: number) =>
    (px[i + 3]! < 8 && px[j + 3]! < 8) ||
    (Math.abs(px[i]! - px[j]!) <= 12 &&
      Math.abs(px[i + 1]! - px[j + 1]!) <= 12 &&
      Math.abs(px[i + 2]! - px[j + 2]!) <= 12 &&
      Math.abs(px[i + 3]! - px[j + 3]!) <= 12)
  if (!corners.every((c) => near(c, bg))) return null
  let x0 = w
  let y0 = h
  let x1 = -1
  let y1 = -1
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++)
      if (!near(at(x, y), bg)) {
        if (x < x0) x0 = x
        if (x > x1) x1 = x
        if (y < y0) y0 = y
        if (y > y1) y1 = y
      }
  if (x1 < 0 || (x0 === 0 && y0 === 0 && x1 === w - 1 && y1 === h - 1)) return null
  return { l: x0 / w, t: y0 / h, r: (w - 1 - x1) / w, b: (h - 1 - y1) / h }
}

function pixelsOf(img: HTMLImageElement, maxSide = 1200) {
  const k = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight, 1))
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.round(img.naturalWidth * k))
  canvas.height = Math.max(1, Math.round(img.naturalHeight * k))
  const c2d = canvas.getContext('2d', { willReadFrequently: true })
  if (!c2d) return null
  c2d.drawImage(img, 0, 0, canvas.width, canvas.height)
  try {
    return {
      px: c2d.getImageData(0, 0, canvas.width, canvas.height).data,
      w: canvas.width,
      h: canvas.height,
    }
  } catch {
    return null
  }
}

/** the extent the whole image would take on the slide, worked back from the cropped frame */
function fullBox(pic: PictureRenderNode) {
  const sr = pic.srcRect ?? NO_CROP
  const w = pic.box.w / Math.max(1 - sr.l - sr.r, 0.01)
  const h = pic.box.h / Math.max(1 - sr.t - sr.b, 0.01)
  return { x: pic.box.x - sr.l * w, y: pic.box.y - sr.t * h, w, h }
}

type Box = { x: number; y: number; w: number; h: number }
type CropEdit = { pic: CropPicture; srcRect: SrcRect | null; box: Box }

/** The pictures a crop command reaches: every selected one that is not locked, in the entered group or on the slide. */
export function cropPictures(ctx: ActionCtx): CropPicture[] {
  if (!ctx.slide) return []
  return ctx.selectedIds.flatMap((id) => {
    const node = ctx.enteredGroupId
      ? memberCropPicture(ctx, id)
      : ctx.slide!.nodes.find((n) => n.sourceId === id)
    return node && takesPictureFormat(node) && !node.locked ? [node as CropPicture] : []
  })
}

const sameRect = (a: SrcRect, b: SrcRect) =>
  (['l', 't', 'r', 'b'] as const).every((k) => Math.abs(a[k] - b[k]) < 1e-4)

/** What one crop command makes of one picture; null when it leaves the picture as it is. */
export function cropEdit(
  pic: CropPicture,
  cmd: { kind: 'auto' | 'fill' | 'fit' | 'reset' } | Extract<CropCommand, { kind: 'aspect' }>,
  image: { width: number; height: number; content?: SrcRect | null } | undefined,
): CropEdit | null {
  const current = pic.srcRect ?? NO_CROP
  if (cmd.kind === 'reset') return pic.srcRect ? { pic, srcRect: null, box: fullBox(pic) } : null
  if (cmd.kind === 'aspect') {
    const next = aspectCrop(pic.box, pic.srcRect, cmd.w / cmd.h)
    return sameRect(next.srcRect, current) ? null : { pic, ...next }
  }
  if (!image?.width || !image.height) return null
  if (cmd.kind === 'auto') {
    const found = image.content
    if (!found) return null
    const full = fullBox(pic)
    return {
      pic,
      srcRect: found,
      box: {
        x: full.x + found.l * full.w,
        y: full.y + found.t * full.h,
        w: full.w * (1 - found.l - found.r),
        h: full.h * (1 - found.t - found.b),
      },
    }
  }
  const next = fillOrFitCrop(cmd.kind, image.width / image.height, pic.box.w / pic.box.h)
  return sameRect(next, current) ? null : { pic, srcRect: next, box: pic.box }
}

async function sendCrops(ctx: () => ActionCtx, edits: CropEdit[]): Promise<RenderSlide | null> {
  const now = ctx()
  const keep = memberSelectionKeeper(now)
  const updated = await window.slidesApi.editPictureSrcRects({
    slideIndex: now.current,
    fitWidthPx: FIT_WIDTH,
    items: edits.map(({ pic, srcRect, box }) => {
      const next = { x: box.x, y: box.y, w: Math.max(1, box.w), h: Math.max(1, box.h) }
      return {
        sourceId: pic.sourceId,
        srcRect,
        // a member's frame goes in its own axes: no group it is in has to be worked through
        ...(pic.groupId
          ? { groupId: pic.groupId, frame: frameChange(pic.box, next) }
          : { boxPx: reframedBox(pic.box, next) }),
      }
    }),
  })
  if (!updated) return null
  if (now.cropTarget) now.setCropTarget(null)
  now.applySlide(now.current, updated)
  keep(updated)
  now.setDirty(true)
  return updated
}

export type CropCommand =
  | { kind: 'crop' | 'auto' | 'fill' | 'fit' | 'reset' }
  | { kind: 'aspect'; w: number; h: number }
  | { kind: 'shape'; prst: string }

/**
 * Crop ▾. Every command but Crop itself reaches each selected picture, in one undo
 * step. On one picture Aspect Ratio, Fill and Fit leave the crop handles up, as PowerPoint does.
 */
export async function runCropCommand(ctx: () => ActionCtx, cmd: CropCommand): Promise<void> {
  if (cmd.kind === 'shape') {
    await formatSelectedPictures(ctx, { geometry: cmd.prst })
    return
  }
  const now = ctx()
  // loaded when first used: the module draws on the canvas library, which unit tests do not load
  const { startCrop } = await import('./picture-edit-actions')
  if (cmd.kind === 'crop') {
    if (!cropPicture(now)) return
    if (now.cropTarget) now.setCropTarget(null)
    else startCrop(now)
    return
  }
  const pics = cropPictures(now)
  if (pics.length === 0) return
  const what = cmd.kind === 'aspect' ? cmd : { kind: cmd.kind }
  const needsImage = cmd.kind === 'auto' || cmd.kind === 'fill' || cmd.kind === 'fit'
  let unread = 0
  const edits = pics.flatMap((pic) => {
    const img = needsImage && pic.dataUrl ? now.images.get(pic.dataUrl) : undefined
    if (needsImage && !img?.naturalWidth) {
      unread += 1
      return []
    }
    const data = cmd.kind === 'auto' && img ? pixelsOf(img) : null
    const edit = cropEdit(
      pic,
      what,
      img && {
        width: img.naturalWidth,
        height: img.naturalHeight,
        content: data && contentCrop(data.px, data.w, data.h),
      },
    )
    return edit ? [edit] : []
  })
  const one = pics.length === 1
  if (edits.length === 0) {
    if (unread) now.setStatus(t('appStatusCutoutNoData'))
    else if (cmd.kind === 'auto') now.setStatus(t('appStatusAutoCropNothing'))
    else if (one && cmd.kind !== 'reset') startCrop(now)
    return
  }
  const updated = await sendCrops(ctx, edits)
  if (!updated) return
  if (cmd.kind === 'reset') now.setStatus(t('appStatusCropRemoved'))
  else if (cmd.kind === 'auto') now.setStatus(t('appStatusCropApplied'))
  else if (one) {
    // the handles go up on the cropped picture: not before the slide that came back is the one shown
    const restart = (tries: number): number =>
      requestAnimationFrame(() => {
        const next = ctx()
        if (next.slide === updated) startCrop(next)
        // another slide, or one that never came: no handles rather than handles on something else
        else if (tries > 0 && next.current === now.current) restart(tries - 1)
      })
    restart(30)
  }
}

/** Change Picture ▸ From Clipboard…: the image on the clipboard takes the picture's place */
export async function replacePictureFromClipboard(ctx: ActionCtx): Promise<void> {
  const pic = cropPicture(ctx)
  if (!pic || pic.groupId) return
  const clip = await window.slidesApi.clipboardExternal('image')
  if (clip.kind !== 'image') {
    ctx.setStatus(t('appStatusClipboardNoPicture'))
    return
  }
  const updated = await window.slidesApi.replacePictureBytes({
    slideIndex: ctx.current,
    sourceId: pic.sourceId,
    base64: clip.base64,
    ext: clip.ext,
  })
  if (!updated || 'error' in updated) return
  ctx.applySlide(ctx.current, updated)
  ctx.setSelectedIds([pic.sourceId])
  ctx.setDirty(true)
}

/**
 * The colour of the picture under a click, for Set Transparent Color. `fx`/`fy`
 * are the click's place in the frame, 0..1, before any flip.
 */
export function pictureColorAt(
  pic: PictureRenderNode,
  img: HTMLImageElement,
  fx: number,
  fy: number,
): string | null {
  const sr = pic.srcRect ?? NO_CROP
  const u = sr.l + (pic.box.flipH ? 1 - fx : fx) * (1 - sr.l - sr.r)
  const v = sr.t + (pic.box.flipV ? 1 - fy : fy) * (1 - sr.t - sr.b)
  if (u < 0 || u > 1 || v < 0 || v > 1) return null
  const canvas = document.createElement('canvas')
  canvas.width = canvas.height = 1
  const c2d = canvas.getContext('2d', { willReadFrequently: true })
  if (!c2d) return null
  const x = Math.min(img.naturalWidth - 1, Math.floor(u * img.naturalWidth))
  const y = Math.min(img.naturalHeight - 1, Math.floor(v * img.naturalHeight))
  c2d.drawImage(img, x, y, 1, 1, 0, 0, 1, 1)
  try {
    const [r, g, b, a] = c2d.getImageData(0, 0, 1, 1).data
    if (!a) return null
    return `#${[r, g, b].map((c) => c!.toString(16).padStart(2, '0')).join('')}`.toUpperCase()
  } catch {
    return null
  }
}
