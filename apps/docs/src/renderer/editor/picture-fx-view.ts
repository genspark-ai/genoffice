/**
 * Picture effects (shadows, reflection, glow, soft edges, bevels,
 * 3-D rotation, recolor, corrections, artistic effects, crop to shape) drawn
 * over a picture node. The picture's own <img> keeps the layout, selection
 * and handles; a canvas with the rendered picture covers it. Rendering runs in
 * a worker and is cached, so a node redrawn with the same formatting (undo,
 * scrolling back, hover previews) shows at once.
 */
import {
  imgEffectsKey,
  needsEffectRendering,
  pictureFormatOf,
  schemeColors,
  type FrameInfo,
  type PictureFormat,
} from '@genoffice/docx-engine/picture-fx'
import { pictureCropOf, type ThemeColors } from '@genoffice/docx-engine'
import { DOMSerializer, type Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { renderPictureFx, type PictureFxResult } from './picture-fx-render'
import type { PictureFxWorkerRequest, PictureFxWorkerResponse } from './picture-fx-worker'

const EMU_PER_CSS_PX = 9525
/** artistic effects scale with the picture's own pixels: keep up to this many */
const MAX_SOURCE_SIDE = 2000
const CACHE_SIZE = 48

let scheme: Record<string, string> = schemeColors(null)

/** the scheme colours picture formatting resolves against now */
export const pictureFxScheme = (): Record<string, string> => scheme
let themeVersion = 0

/** the document theme the formatting's scheme colours resolve against */
export function setPictureFxTheme(theme: ThemeColors | null): void {
  scheme = schemeColors(theme)
  themeVersion++
}

type Attrs = Record<string, unknown>

/** what the renderer needs of a picture, from a picture block or a run picture */
interface PictureSource {
  format: PictureFormat | null
  /** the file's corrections (imgEffectsKey): already baked into `url` */
  fileImgFx: string
  url: string
  /** the original picture behind the file's corrections, when drawable */
  layerUrl: string | null
  W: number
  H: number
  rot: number
  flipH: boolean
  flipV: boolean
  crop: FrameInfo['crop'] | null
}

const formatCache = new Map<string, PictureFormat | null>()

/** the formatting a run picture's drawing XML carries (cached: renderHTML asks often) */
export function runPictureFormat(xml: string): PictureFormat | null {
  let f = formatCache.get(xml)
  if (f === undefined) {
    f = xml.includes('<pic:pic') ? pictureFormatOf(xml) : null
    formatCache.set(xml, f)
    if (formatCache.size > 400) formatCache.delete(formatCache.keys().next().value!)
  }
  return f
}

function blockSource(attrs: Attrs): PictureSource {
  return {
    format: (attrs.pictureFormat as PictureFormat | null) ?? null,
    fileImgFx: (attrs.pictureFileImgFx as string | null) ?? '',
    url: String(attrs.imageDataUrl ?? ''),
    layerUrl: (attrs.imageLayerDataUrl as string | null) ?? null,
    W: Number(attrs.imageWidthPx) || 0,
    H: Number(attrs.imageHeightPx) || 0,
    rot: Number(attrs.imageRotDeg ?? 0) || 0,
    flipH: !!attrs.imageFlipH,
    flipV: !!attrs.imageFlipV,
    crop: (attrs.imageCrop as FrameInfo['crop'] | null) ?? null,
  }
}

function runSource(attrs: Attrs): PictureSource {
  const xml = String(attrs.xml ?? '')
  return {
    format: runPictureFormat(xml),
    fileImgFx: (attrs.fileImgFx as string | null) ?? '',
    url: String(attrs.dataUrl ?? ''),
    layerUrl: (attrs.layerDataUrl as string | null) ?? null,
    W: Number(attrs.widthPx) || 0,
    H: Number(attrs.heightPx) || 0,
    rot: Number(attrs.rotDeg ?? 0) || 0,
    flipH: !!attrs.flipH,
    flipV: !!attrs.flipV,
    crop: pictureCropOf(xml) ?? null,
  }
}

/** the corrections differ from those baked into the file's picture */
const pixelFxChanged = (src: PictureSource): boolean => imgEffectsKey(src.format) !== src.fileImgFx

function active(src: PictureSource): boolean {
  if (!src.url || !src.W || !src.H) return false
  return needsEffectRendering(src.format) || pixelFxChanged(src)
}

/** the picture block needs the effect renderer instead of the plain <img> + CSS */
export function pictureFxActive(attrs: Attrs): boolean {
  if (attrs.imageMetafile || attrs.imageVector) return false
  return active(blockSource(attrs))
}

/** the run picture needs the effect renderer */
export function runPictureFxActive(attrs: Attrs): boolean {
  if (attrs.rule || attrs.layers || attrs.vector) return false
  return active(runSource(attrs))
}

// ---------- worker ----------

let worker: Worker | null | undefined
let nextId = 0
const waiting = new Map<number, (r: PictureFxWorkerResponse) => void>()

function getWorker(): Worker | null {
  if (worker !== undefined) return worker
  try {
    worker = new Worker(new URL('./picture-fx-worker.ts', import.meta.url), { type: 'module' })
    worker.onmessage = (e: MessageEvent<PictureFxWorkerResponse>) => {
      waiting.get(e.data.id)?.(e.data)
      waiting.delete(e.data.id)
    }
    worker.onerror = () => {
      for (const [id, done] of waiting) done({ id, ok: false, error: 'picture worker failed' })
      waiting.clear()
      worker?.terminate()
      worker = null
    }
  } catch {
    worker = null
  }
  return worker
}

function runRender(req: Omit<PictureFxWorkerRequest, 'id'>): Promise<PictureFxResult> {
  const w = getWorker()
  if (!w) return Promise.resolve().then(() => renderPictureFx(req))
  const id = ++nextId
  return new Promise((resolve, reject) => {
    waiting.set(id, (r) => (r.ok ? resolve(r) : reject(new Error(r.error))))
    w.postMessage({ ...req, id }, [req.bitmap])
  })
}

// ---------- sources ----------

const sourceCache = new Map<string, Promise<Blob>>()

/** the bytes behind a picture URL; a data URL is decoded here (the page may not fetch one) */
export async function pictureBlob(url: string): Promise<Blob> {
  const data = /^data:([^;,]+)?(;base64)?,(.*)$/s.exec(url)
  if (data) {
    const body = data[2] ? atob(data[3]!) : decodeURIComponent(data[3]!)
    const bytes = new Uint8Array(body.length)
    for (let i = 0; i < body.length; i++) bytes[i] = body.charCodeAt(i)
    return new Blob([bytes], { type: data[1] || 'application/octet-stream' })
  }
  const r = await fetch(url)
  if (!r.ok) throw new Error(`picture ${r.status}`)
  return r.blob()
}

function sourceBlob(url: string): Promise<Blob> {
  let p = sourceCache.get(url)
  if (!p) {
    p = pictureBlob(url)
    sourceCache.set(url, p)
    if (sourceCache.size > CACHE_SIZE) sourceCache.delete(sourceCache.keys().next().value!)
    p.catch(() => sourceCache.delete(url))
  }
  return p
}

const bitmapCache = new Map<string, Promise<ImageBitmap>>()

/** the picture decoded at the size the render needs (never upscaled); a copy the caller owns */
async function decodeAt(url: string, needW: number, needH: number): Promise<ImageBitmap> {
  const key = `${Math.round(needW)}x${Math.round(needH)} ${url}`
  let p = bitmapCache.get(key)
  if (!p) {
    p = decodeOnce(url, needW, needH)
    bitmapCache.set(key, p)
    if (bitmapCache.size > 12) {
      const [oldest, gone] = bitmapCache.entries().next().value!
      bitmapCache.delete(oldest)
      void gone.then((b) => b.close()).catch(() => {})
    }
    p.catch(() => bitmapCache.delete(key))
  }
  return createImageBitmap(await p)
}

async function decodeOnce(url: string, needW: number, needH: number): Promise<ImageBitmap> {
  const full = await createImageBitmap(await sourceBlob(url))
  const k = Math.min(1, Math.max(needW / full.width, needH / full.height))
  if (k > 0.85) return full
  const resized = await createImageBitmap(full, {
    resizeWidth: Math.max(1, Math.round(full.width * k)),
    resizeHeight: Math.max(1, Math.round(full.height * k)),
    resizeQuality: 'high',
  })
  full.close()
  return resized
}

// ---------- rendering ----------

const renders = new Map<string, Promise<PictureFxResult>>()

interface Job {
  url: string
  format: PictureFormat
  frame: FrameInfo
  withImgEffects: boolean
  scale: number
}

const NO_FORMAT: PictureFormat = {
  geom: null,
  ln: null,
  effectLst: null,
  scene3d: null,
  sp3d: null,
  blipFx: [],
  imgEffects: [],
  layerEmbed: '',
}

function jobOf(src: PictureSource, scale: number): Job {
  const changed = pixelFxChanged(src)
  return {
    // the blip already holds the file's corrections; changed ones start from the original
    url: changed ? (src.layerUrl ?? src.url) : src.url,
    format: src.format ?? NO_FORMAT,
    withImgEffects: changed,
    scale,
    frame: {
      extW: src.W * EMU_PER_CSS_PX,
      extH: src.H * EMU_PER_CSS_PX,
      rot: src.rot,
      flipH: src.flipH,
      flipV: src.flipV,
      ...(src.crop ? { crop: src.crop } : {}),
    },
  }
}

const deviceScale = () => Math.min(2, Math.max(1, window.devicePixelRatio || 1))

function render(job: Job): Promise<PictureFxResult> {
  const key = JSON.stringify([job, themeVersion])
  let p = renders.get(key)
  if (p) {
    // most recently used last
    renders.delete(key)
    renders.set(key, p)
    return p
  }
  const crop = job.frame.crop ?? { l: 0, t: 0, r: 0, b: 0 }
  const needW =
    ((job.frame.extW / EMU_PER_CSS_PX) * job.scale) / Math.max(0.05, 1 - crop.l - crop.r)
  const needH =
    ((job.frame.extH / EMU_PER_CSS_PX) * job.scale) / Math.max(0.05, 1 - crop.t - crop.b)
  // effects that work on the picture's own pixels keep more of them
  const keep = job.withImgEffects ? MAX_SOURCE_SIDE : Math.max(needW, needH)
  const k = Math.min(1, keep / Math.max(needW, needH))
  p = decodeAt(job.url, Math.max(needW, needW * k), Math.max(needH, needH * k)).then((bitmap) =>
    runRender({
      bitmap,
      format: job.format,
      frame: job.frame,
      scheme,
      withImgEffects: job.withImgEffects,
      scale: job.scale,
    }),
  )
  renders.set(key, p)
  if (renders.size > CACHE_SIZE) renders.delete(renders.keys().next().value!)
  p.catch(() => renders.delete(key))
  return p
}

/** the CSS transform that undoes `fns` (rotations and mirror flips) */
function inverseTransform(fns: string): string {
  const parts = fns.match(/[a-zA-Z]+\([^)]*\)/g) ?? []
  return parts
    .reverse()
    .map((f) => f.replace(/rotate\((-?[\d.]+)deg\)/, (_m, a: string) => `rotate(${-Number(a)}deg)`))
    .join(' ')
}

function paint(
  wrap: HTMLElement,
  img: HTMLImageElement,
  r: PictureFxResult,
  scale: number,
  W: number,
  H: number,
): void {
  wrap.querySelector(':scope > canvas.doc-picture-fx')?.remove()
  const canvas = document.createElement('canvas')
  canvas.className = 'doc-picture-fx'
  canvas.width = r.width
  canvas.height = r.height
  canvas.getContext('2d')?.putImageData(new ImageData(r.pixels, r.width, r.height), 0, 0)
  const cropped = wrap.classList.contains('doc-img-crop')
  // the picture's unturned box: the crop window, or the <img> inside its border
  const boxLeft = cropped ? 0 : img.offsetLeft + img.clientLeft
  const boxTop = cropped ? 0 : img.offsetTop + img.clientTop
  const left = boxLeft + W / 2 + r.offX
  const top = boxTop + H / 2 + r.offY
  const style = [
    'position:absolute',
    `left:${left}px`,
    `top:${top}px`,
    `width:${r.width / scale}px`,
    `height:${r.height / scale}px`,
    'pointer-events:none',
  ]
  // the crop window turns with the picture; the render is already in page orientation
  const turned = cropped ? wrap.style.transform : ''
  if (turned) {
    style.push(
      `transform-origin:${boxLeft + W / 2 - left}px ${boxTop + H / 2 - top}px`,
      `transform:${inverseTransform(turned)}`,
    )
  }
  canvas.setAttribute('style', style.join(';'))
  wrap.insertBefore(canvas, wrap.firstChild)
  wrap.classList.add('doc-picture-fx-ready')
}

/** draws the formatted picture over the node's <img>; returns the cleanup */
export function mountPictureFx(dom: HTMLElement, attrs: Attrs): () => void {
  const wrap = dom.querySelector<HTMLElement>('.doc-img-wrap[data-picture-fx]')
  const img = wrap?.querySelector<HTMLImageElement>('img.doc-protected-img')
  if (!wrap || !img) return () => {}
  const scale = deviceScale()
  const job = jobOf(blockSource(attrs), scale)
  let live = true
  render(job).then(
    (r) => {
      if (!live) return
      // the box is measured once the node is in the page
      const place = () =>
        live && paint(wrap, img, r, scale, Number(attrs.imageWidthPx), Number(attrs.imageHeightPx))
      if (img.isConnected) place()
      else requestAnimationFrame(place)
    },
    () => {
      // the plain picture stays visible when the render fails
      if (live) wrap.removeAttribute('data-picture-fx')
    },
  )
  return () => {
    live = false
  }
}

// ---------- run pictures ----------

const blobUrls = new Map<PictureFxResult, Promise<string>>()
/** the render key each run picture's <img> is showing or waiting for */
const runPaintKeys = new WeakMap<HTMLImageElement, string>()
let paintSeq = 0

/** the render as an image URL (run pictures draw it through their own <img>) */
function resultUrl(r: PictureFxResult): Promise<string> {
  let p = blobUrls.get(r)
  if (!p) {
    const canvas = document.createElement('canvas')
    canvas.width = r.width
    canvas.height = r.height
    canvas.getContext('2d')?.putImageData(new ImageData(r.pixels, r.width, r.height), 0, 0)
    p = new Promise((resolve, reject) =>
      canvas.toBlob(
        (b) => (b ? resolve(URL.createObjectURL(b)) : reject(new Error('png'))),
        'image/png',
      ),
    )
    blobUrls.set(r, p)
  }
  return p
}

/**
 * Shows the render in a run picture's own <img>: the picture keeps its box (it
 * floats, wraps and is selected as before) and the render, at its device scale,
 * paints round it unclipped.
 */
async function paintRunPicture(view: EditorView, img: HTMLImageElement): Promise<void> {
  let pos: number
  try {
    pos = view.posAtDOM(img, 0)
  } catch {
    return
  }
  const node = view.state.doc.nodeAt(pos)
  if (node?.type.name !== 'docInlineImage') return
  await paintRunImg(img, node.attrs)
}

async function paintRunImg(img: HTMLImageElement, attrs: Attrs): Promise<void> {
  const src = runSource(attrs)
  const scale = deviceScale()
  const job = jobOf(src, scale)
  const key = JSON.stringify([job, themeVersion])
  // the key stays off the DOM: it holds the whole picture as a data URL, and the
  // markup of run pictures is copied into print
  runPaintKeys.set(img, key)
  img.dataset.pictureFxKey = String(++paintSeq)
  try {
    const r = await render(job)
    const url = await resultUrl(r)
    // the node was redrawn with other formatting meanwhile
    if (runPaintKeys.get(img) !== key) return
    img.srcset = `${url} ${scale}x`
    img.style.objectFit = 'none'
    img.style.objectPosition = `${src.W / 2 + r.offX}px ${src.H / 2 + r.offY}px`
    img.style.overflow = 'visible'
    img.classList.add('doc-picture-fx-ready')
  } catch {
    // the plain picture stays
  }
}

/**
 * Shows a run picture as `node` (the picture with other formatting) would draw
 * it, in its current <img>: the img takes the attributes that node renders with
 * and, when it needs the effect renderer, the render.
 */
export function previewRunPicture(dom: HTMLElement, node: PmNode): void {
  const img = dom.matches('img') ? (dom as HTMLImageElement) : dom.querySelector('img')
  const toDOM = node.type.spec.toDOM
  if (!img || !toDOM) return
  const drawn = DOMSerializer.renderSpec(document, toDOM(node)).dom as HTMLElement
  const fresh = drawn.matches('img') ? drawn : drawn.querySelector('img')
  if (!fresh) return
  for (const name of ['style', 'class', 'data-picture-fx']) {
    const v = fresh.getAttribute(name)
    if (v === null) img.removeAttribute(name)
    else img.setAttribute(name, v)
  }
  img.removeAttribute('srcset')
  runPaintKeys.delete(img)
  delete img.dataset.pictureFxKey
  if (fresh.hasAttribute('data-picture-fx')) void paintRunImg(img, node.attrs)
}

const previews = new WeakMap<HTMLElement, () => void>()

/** shows a picture block with the formatting `attrs` carry, over its current <img> */
export function previewBlockPicture(dom: HTMLElement, attrs: Attrs): void {
  const wrap = dom.querySelector<HTMLElement>('.doc-img-wrap')
  if (!wrap) return
  previews.get(dom)?.()
  if (!pictureFxActive(attrs)) {
    wrap.querySelector(':scope > canvas.doc-picture-fx')?.remove()
    wrap.classList.remove('doc-picture-fx-ready')
    return
  }
  wrap.setAttribute('data-picture-fx', '')
  if (!wrap.style.position) wrap.style.position = 'relative'
  previews.set(dom, mountPictureFx(dom, attrs))
}

function scanRunPictures(view: EditorView): void {
  for (const img of view.dom.querySelectorAll<HTMLImageElement>(
    'img.doc-inline-img[data-picture-fx]',
  )) {
    if (img.dataset.pictureFxKey === undefined) void paintRunPicture(view, img)
  }
}

/** renders the formatting of pictures inside text lines as their nodes are drawn */
export function pictureFxPlugin(): Plugin {
  return new Plugin({
    key: new PluginKey('pictureFx'),
    view: (view) => {
      let frame = 0
      const schedule = () => {
        if (frame) return
        frame = requestAnimationFrame(() => {
          frame = 0
          scanRunPictures(view)
        })
      }
      schedule()
      return {
        update: schedule,
        destroy: () => cancelAnimationFrame(frame),
      }
    },
  })
}

// ---------- gallery thumbnails ----------

/**
 * The selected picture drawn with `format`, fitted into `size` px: what a
 * gallery item shows. Resolves to an image URL and its CSS size.
 */
export async function renderPictureThumb(
  kind: 'block' | 'run',
  attrs: Attrs,
  format: PictureFormat,
  size: number,
): Promise<{ url: string; width: number; height: number }> {
  const base = kind === 'block' ? blockSource(attrs) : runSource(attrs)
  const src = { ...base, format }
  const dpr = deviceScale()
  // the whole picture with its effects fits the cell: effects reach past the box
  const scale = Math.min(1, size / Math.max(src.W, src.H) / 1.25) * dpr
  const r = await render(jobOf(src, scale))
  return { url: await resultUrl(r), width: r.width / dpr, height: r.height / dpr }
}
