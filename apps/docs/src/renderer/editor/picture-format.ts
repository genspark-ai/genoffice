/**
 * Picture Format on the selected picture: corrections, colour, artistic
 * effects, transparency, picture styles, border and effects. A picture block
 * keeps its formatting on the node (pictureFormat, written into its drawing at
 * save); a picture inside a line of text keeps it in its drawing XML.
 *
 * Corrections and artistic effects change pixels: the original is kept
 * picture as an a14:imgLayer and stores the corrected picture as the blip. A
 * changed picture shows its corrections at once (picture-fx-view renders them
 * from the original); bakePictureCorrections writes the corrected picture
 * before a save.
 */
import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { NodeSelection } from '@tiptap/pm/state'
import { setPictureCrop, type ImageEffects } from '@genoffice/docx-engine'
import {
  applyImgEffect,
  applyPictureOps,
  attr,
  child,
  EMPTY_PICTURE_FORMAT,
  formatKey,
  hasPictureFormatting,
  Img,
  imgEffectsKey,
  local,
  pictureEffectExtent,
  pictureFormatState,
  toXml,
  writePictureFormat,
  type PictureFormat,
  type PictureFormatState,
  type PictureOp,
} from '@genoffice/docx-engine/picture-fx'
import { heldPictureToken } from './convert'
import {
  pictureBlob,
  previewBlockPicture,
  previewRunPicture,
  runPictureFormat,
} from './picture-fx-view'

export type { PictureOp }

export interface SelectedPicture {
  kind: 'block' | 'run'
  pos: number
  node: PmNode
  format: PictureFormat
}

/** the picture the Picture Format tab works on */
export function selectedPicture(editor: Editor): SelectedPicture | null {
  const sel = editor.state.selection
  if (!(sel instanceof NodeSelection)) return null
  const { node } = sel
  if (node.type.name === 'docProtected') {
    if (node.attrs.blockType !== 'image' || !node.attrs.imageDataUrl) return null
    if (node.attrs.imageMetafile || node.attrs.imageVector) return null
    const format = (node.attrs.pictureFormat as PictureFormat | null) ?? EMPTY_PICTURE_FORMAT
    return { kind: 'block', pos: sel.from, node, format }
  }
  if (node.type.name === 'docInlineImage') {
    const { attrs } = node
    if (attrs.rule || attrs.layers || attrs.vector || !attrs.dataUrl || !attrs.xml) return null
    const format = runPictureFormat(String(attrs.xml)) ?? EMPTY_PICTURE_FORMAT
    return { kind: 'run', pos: sel.from, node, format }
  }
  return null
}

/** what the galleries highlight for the selected picture */
export function selectedPictureFormatState(editor: Editor): PictureFormatState | null {
  const pic = selectedPicture(editor)
  return pic ? pictureFormatState(pic.format) : null
}

/** the file's corrections (imgEffectsKey) the picture's pixels already hold */
function fileCorrections(pic: SelectedPicture): string {
  const attrs = pic.node.attrs
  return String((pic.kind === 'block' ? attrs.pictureFileImgFx : attrs.fileImgFx) ?? '')
}

/** the original picture behind the corrections, when the browser can draw it */
function baseLayer(pic: SelectedPicture): string | null {
  const attrs = pic.node.attrs
  return (pic.kind === 'block' ? attrs.imageLayerDataUrl : attrs.layerDataUrl) as string | null
}

const blipUrl = (pic: SelectedPicture): string =>
  String((pic.kind === 'block' ? pic.node.attrs.imageDataUrl : pic.node.attrs.dataUrl) ?? '')

/** the display recolor attributes the plain <img> + CSS path draws, as the format states them */
function formatImageEffects(format: PictureFormat): ImageEffects | null {
  const out: ImageEffects = {}
  for (const e of format.blipFx) {
    switch (local(e)) {
      case 'lum': {
        const bright = Number(attr(e, 'bright') ?? 0) / 100000
        const contrast = Number(attr(e, 'contrast') ?? 0) / 100000
        if (bright) out.bright = bright
        if (contrast) out.contrast = contrast
        break
      }
      case 'grayscl':
        out.grayscale = true
        break
      case 'biLevel': {
        const thresh = attr(e, 'thresh')
        out.biLevelThresh = thresh !== undefined && thresh !== '' ? Number(thresh) / 100000 : 0.5
        break
      }
    }
  }
  return Object.keys(out).length ? out : null
}

/** the outline attributes the plain <img> + CSS path draws, as the format states them */
function formatLineBorder(format: PictureFormat): { color: string; widthPt: number } | null {
  const ln = format.ln
  if (!ln || child(ln, 'a:noFill')) return null
  const fill = child(ln, 'a:solidFill')
  const clr = fill ? child(fill, 'a:srgbClr') : undefined
  const color = (clr ? attr(clr, 'val') : '') ?? ''
  if (!/^[0-9A-Fa-f]{6}$/.test(color)) return null
  const w = Number(attr(ln, 'w') ?? '')
  return { color: color.toUpperCase(), widthPt: Number.isFinite(w) && w > 0 ? w / 12700 : 0.75 }
}

/**
 * The node attributes that carry `format` (and the original picture for new corrections).
 *
 * A picture corrected in Word keeps its original as an HD Photo (.wdp) layer, which the
 * browser cannot draw. Its pixels already hold the file's corrections, so a change starts
 * from those pixels: the picture as it is becomes the layer and only the new corrections
 * apply on top (the file's unchanged ones are already in the pixels).
 */
function attrsWith(
  pic: SelectedPicture,
  formatIn: PictureFormat,
  resetTransform = false,
): Record<string, unknown> {
  const attrs = pic.node.attrs
  const fileFx = fileCorrections(pic)
  const base = baseLayer(pic)
  let format = formatIn
  let rebasedLayer: string | null = null
  if (fileFx && !base && imgEffectsKey(format) !== fileFx) {
    const fresh = format.imgEffects.filter((e) => !fileFx.includes(toXml(e)))
    format = { ...format, imgEffects: fresh }
    if (fresh.length) {
      format.layerEmbed = heldPictureToken()
      rebasedLayer = blipUrl(pic) || null
    } else {
      format.layerEmbed = ''
    }
  }
  // first corrections on a picture: the picture as it is becomes their original layer
  if (format.imgEffects.length && !format.layerEmbed) format.layerEmbed = heldPictureToken()
  // a picture corrected in a file whose original layer cannot be drawn keeps its own
  // layer reference until a correction changes it
  const layerData =
    base ?? rebasedLayer ?? (format.imgEffects.length && !fileFx ? blipUrl(pic) || null : null)
  if (pic.kind === 'block') {
    // an in-line picture's line makes room for what its formatting draws past it
    const W = Number(attrs.imageWidthPx)
    const H = Number(attrs.imageHeightPx)
    const reach =
      !attrs.imageWrap && W > 0 && H > 0
        ? pictureEffectExtent(format, {
            extW: W * 9525,
            extH: H * 9525,
            rot: Number(attrs.imageRotDeg ?? 0) || 0,
          })
        : null
    return {
      ...attrs,
      ...(reach
        ? {
            imageEffectExtentTopPx: reach.t ? Math.round((reach.t / 9525) * 100) / 100 : null,
            imageEffectExtentBottomPx: reach.b ? Math.round((reach.b / 9525) * 100) / 100 : null,
          }
        : {}),
      pictureFormat: hasPictureFormatting(format) ? format : null,
      imageLayerDataUrl: layerData,
      imageEffects: formatImageEffects(format),
      imageBorder: formatLineBorder(format),
      ...(resetTransform ? { imageRotDeg: null, imageFlipH: false, imageFlipV: false } : {}),
    }
  }
  return {
    ...attrs,
    xml: writePictureFormat(String(attrs.xml), format),
    layerDataUrl: layerData,
    effects: formatImageEffects(format),
    border: formatLineBorder(format),
    ...(resetTransform ? { rotDeg: null, flipH: false, flipV: false } : {}),
  }
}

/** formatKey with a plain rectangle geometry treated as no geometry (reset writes it so) */
function resetFormatKey(f: PictureFormat | null | undefined): string {
  if (!f) return ''
  const plainRect =
    !f.geom ||
    (f.geom.n === 'a:prstGeom' &&
      attr(f.geom, 'prst') === 'rect' &&
      !f.geom.c.some((c) => c.c.length > 0))
  return formatKey({ ...f, geom: plainRect ? null : f.geom })
}

export interface ResetPictureOptions {
  /** the picture's own size, when Reset Picture & Size also restores it */
  size?: { w: number; h: number } | null
  /** remove the crop, as Reset Picture & Size does */
  crop?: boolean
}

/**
 * Word's Reset Picture: every formatting change goes (corrections, colour,
 * effects, outline, shape, rotation and flips), keeping the picture's size,
 * crop and place. Reset Picture & Size adds its own size and removes the crop.
 * A picture corrected in Word keeps the file's corrections whose HD Photo
 * layer the browser cannot draw: the rest still resets. One undo step.
 */
export function resetSelectedPicture(editor: Editor, opts: ResetPictureOptions = {}): boolean {
  const pic = selectedPicture(editor)
  if (!pic || !editor.isEditable) return false
  const keepFile = !!fileCorrections(pic) && !baseLayer(pic)
  const reset = applyPictureOps(pic.format, [{ op: 'reset' }])
  if (keepFile) {
    reset.imgEffects = pic.format.imgEffects
    reset.layerEmbed = pic.format.layerEmbed
  }
  let attrs = attrsWith(pic, reset, true)
  if (opts.crop) {
    if (pic.kind === 'block') {
      attrs = { ...attrs, imageCrop: null }
    } else {
      const xml = setPictureCrop(String(attrs.xml ?? ''), { l: 0, t: 0, r: 0, b: 0 })
      attrs = { ...attrs, xml }
    }
  }
  if (opts.size) {
    attrs =
      pic.kind === 'block'
        ? { ...attrs, imageWidthPx: opts.size.w, imageHeightPx: opts.size.h }
        : { ...attrs, widthPx: opts.size.w, heightPx: opts.size.h }
  }
  const before = pic.node.attrs
  const changed = Object.keys(attrs).some((key) =>
    key === 'pictureFormat'
      ? resetFormatKey(attrs[key] as PictureFormat | null) !==
        resetFormatKey(before[key] as PictureFormat | null)
      : JSON.stringify(attrs[key]) !== JSON.stringify(before[key]),
  )
  if (!changed) return false
  const tr = editor.state.tr.setNodeMarkup(pic.pos, undefined, attrs)
  tr.setSelection(NodeSelection.create(tr.doc, pic.pos))
  editor.view.dispatch(tr)
  return true
}

/**
 * Applies Picture Format operations to the selected picture, as one undoable step.
 * Reset Picture leaves a picture corrected in Word whose original layer cannot be
 * drawn as it is: dropping the layer would keep the corrected pixels and lose the
 * picture's original.
 */
export function applyPictureFormat(editor: Editor, ops: readonly PictureOp[]): boolean {
  if (ops.length === 1 && ops[0].op === 'reset') return resetSelectedPicture(editor)
  const pic = selectedPicture(editor)
  if (!pic || !editor.isEditable) return false
  const keepFile = !!fileCorrections(pic) && !baseLayer(pic)
  const applied = keepFile ? ops.filter((o) => o.op !== 'reset') : ops
  if (!applied.length) return false
  const format = applyPictureOps(pic.format, applied)
  const tr = editor.state.tr.setNodeMarkup(pic.pos, undefined, attrsWith(pic, format))
  tr.setSelection(NodeSelection.create(tr.doc, pic.pos))
  editor.view.dispatch(tr)
  return true
}

/**
 * Shows the selected picture as `ops` would leave it (a gallery item under the
 * pointer) without changing the document; null shows it as it is again.
 */
export function previewPictureFormat(editor: Editor, ops: readonly PictureOp[] | null): void {
  const pic = selectedPicture(editor)
  if (!pic) return
  const dom = editor.view.nodeDOM(pic.pos) as HTMLElement | null
  if (!dom) return
  const attrs = ops ? attrsWith(pic, applyPictureOps(pic.format, ops)) : pic.node.attrs
  if (pic.kind === 'block') previewBlockPicture(dom, attrs)
  else previewRunPicture(dom, pic.node.type.create(attrs, null, pic.node.marks))
}

// ---------- baking corrections before a save ----------

const RASTER = /^data:image\/(?:png|jpeg|gif);base64,/

async function dataUrlOf(url: string): Promise<string> {
  if (RASTER.test(url)) return url
  const blob = await pictureBlob(url)
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => resolve(String(reader.result))
    reader.onerror = () => reject(reader.error ?? new Error('read'))
    reader.readAsDataURL(blob)
  })
}

/** the picture with its corrections and artistic effects, as stored in the blip */
async function correctedPicture(originalUrl: string, format: PictureFormat): Promise<string> {
  const bitmap = await createImageBitmap(await pictureBlob(originalUrl))
  const canvas = document.createElement('canvas')
  canvas.width = bitmap.width
  canvas.height = bitmap.height
  const ctx = canvas.getContext('2d', { willReadFrequently: true })
  if (!ctx) throw new Error('no 2d context')
  ctx.drawImage(bitmap, 0, 0)
  bitmap.close()
  const data = ctx.getImageData(0, 0, canvas.width, canvas.height)
  const img = Img.fromRgba8(canvas.width, canvas.height, data.data)
  for (const e of format.imgEffects) {
    const num: Record<string, number> = {}
    for (const [k, v] of e.a) if (v !== '' && Number.isFinite(Number(v))) num[k] = Number(v)
    applyImgEffect(img, local(e), num)
  }
  data.data.set(img.toRgba8())
  ctx.putImageData(data, 0, 0)
  return canvas.toDataURL('image/png')
}

/** the drawing's blip pointed at another relationship (or placeholder) */
export function retargetBlipEmbed(xml: string, rId: string): string {
  return xml.replace(/(<a:blip\b[^>]*?\br:embed=")[^"]*(")/, `$1${rId}$2`)
}

interface Pending {
  pos: number
  node: PmNode
  kind: 'block' | 'run'
  format: PictureFormat
  original: string
}

function pendingPictures(editor: Editor): Pending[] {
  const out: Pending[] = []
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === 'docProtected' && node.attrs.blockType === 'image') {
      const format = (node.attrs.pictureFormat as PictureFormat | null) ?? EMPTY_PICTURE_FORMAT
      const file = (node.attrs.pictureFileImgFx as string | null) ?? ''
      if (imgEffectsKey(format) !== file) {
        // a picture corrected in a file whose layer cannot be drawn has the layer
        // rebased to its own pixels when it changes (`attrsWith`), so this is the
        // picture before the new corrections
        const original =
          (node.attrs.imageLayerDataUrl as string | null) ?? (file ? null : node.attrs.imageDataUrl)
        if (original) out.push({ pos, node, kind: 'block', format, original: String(original) })
      }
      return false
    }
    if (node.type.name === 'docInlineImage' && node.attrs.xml && !node.attrs.rule) {
      const format = runPictureFormat(String(node.attrs.xml)) ?? EMPTY_PICTURE_FORMAT
      const file = (node.attrs.fileImgFx as string | null) ?? ''
      if (imgEffectsKey(format) !== file) {
        const original =
          (node.attrs.layerDataUrl as string | null) ?? (file ? null : node.attrs.dataUrl)
        if (original) out.push({ pos, node, kind: 'run', format, original: String(original) })
      }
    }
    return true
  })
  return out
}

/**
 * Writes the corrected picture of every picture whose corrections changed: the
 * blip gets the corrected bytes, the original stays as the layer. Not an undo
 * step: the formatting the user set is already one.
 */
export async function bakePictureCorrections(editor: Editor): Promise<void> {
  const pending = pendingPictures(editor)
  if (!pending.length) return
  const done = await Promise.all(
    pending.map(async (p) => {
      try {
        const original = await dataUrlOf(p.original)
        const corrected = p.format.imgEffects.length
          ? await correctedPicture(original, p.format)
          : original
        return { ...p, original, corrected }
      } catch {
        return null
      }
    }),
  )
  let tr = editor.state.tr
  for (const d of done) {
    if (!d) continue
    // the node may have moved or changed while the pictures were drawn
    const node = tr.doc.nodeAt(d.pos)
    if (node !== d.node) continue
    const key = imgEffectsKey(d.format) || null
    const blipToken = heldPictureToken()
    if (d.kind === 'block') {
      tr = tr.setNodeMarkup(d.pos, undefined, {
        ...node.attrs,
        imageDataUrl: d.corrected,
        imageLayerDataUrl: key ? d.original : null,
        pictureFileImgFx: key,
        pictureBlipToken: blipToken,
      })
    } else {
      tr = tr.setNodeMarkup(d.pos, undefined, {
        ...node.attrs,
        dataUrl: d.corrected,
        layerDataUrl: key ? d.original : null,
        fileImgFx: key,
        xml: retargetBlipEmbed(String(node.attrs.xml), blipToken),
      })
    }
  }
  if (tr.docChanged) editor.view.dispatch(tr.setMeta('addToHistory', false))
}

const OP_NAMES = new Set<string>([
  'sharpen',
  'brightContrast',
  'saturation',
  'temperature',
  'recolor',
  'artistic',
  'transparency',
  'transparentColor',
  'style',
  'lineNone',
  'lineColor',
  'lineWeight',
  'lineDash',
  'shadow',
  'reflection',
  'glow',
  'softEdge',
  'bevel',
  'effectsPreset',
  'camera',
  'cameraRotation',
  'shadowCustom',
  'glowCustom',
  'softEdgeCustom',
  'reflectionCustom',
  'bevelCustom',
  'geometry',
  'reset',
])

/** the operations a picture-format command payload carries; null when it is not a list of them */
export function parsePictureOps(payload: string | undefined): PictureOp[] | null {
  if (!payload) return null
  try {
    const ops: unknown = JSON.parse(payload)
    if (!Array.isArray(ops) || !ops.length) return null
    const ok = ops.every(
      (o) => !!o && typeof o === 'object' && OP_NAMES.has(String((o as { op?: unknown }).op)),
    )
    return ok ? (ops as PictureOp[]) : null
  } catch {
    return null
  }
}
