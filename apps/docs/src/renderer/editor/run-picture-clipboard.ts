import { DOMSerializer, type Node as PmNode, type Schema } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { parseLazyMediaUrl, runPictureAltOf, type ImageEffects } from '@genoffice/docx-engine'
import { MAX_COPY_IMAGE_META_CHARS } from '../../shared/ipc'
import { heldPictureToken } from './convert'
import { PERSISTABLE_IMAGE_URL } from './persistable-image'
import { pictureDisplaySrc } from './picture-vectors'
import { tableClipboardNodes } from './table-clipboard'

type Attrs = Record<string, unknown>

const BLIP_EMBED = /(<a:blip\b[^>]*\br:embed=")[^"]*(")/
const DOCPR_ID = /(<wp:docPr\b[^>]*?\sid=")[^"]*(")/

/**
 * A drawing as a second picture of the file: the same XML under a placeholder
 * the save swaps for a media part and a drawing id of its own. '' when it is
 * not one embedded picture; the save then draws a plain one from the bytes.
 */
export function ownDrawingXml(xml: string): string {
  if ((xml.match(/<pic:pic[\s>]/g) ?? []).length !== 1) return ''
  if (!BLIP_EMBED.test(xml) || !DOCPR_ID.test(xml)) return ''
  const token = heldPictureToken()
  return xml.replace(BLIP_EMBED, `$1${token}$2`).replace(DOCPR_ID, `$1${token}$2`)
}

/**
 * ownDrawingXml for a drawing that came through the clipboard, where the
 * document it lands in may be another one and the markup may be anybody's:
 * only a w:drawing of one picture whose single relationship is its bytes.
 */
function pastedDrawingXml(xml: string): string {
  if (!/^<w:drawing>[\s\S]*<\/w:drawing>$/.test(xml)) return ''
  if (/<\/?(?:w|v|o|mc|wps|wpg|wpc):/.test(xml.slice('<w:drawing>'.length, -'</w:drawing>'.length)))
    return ''
  if ((xml.match(/\br:[A-Za-z]+\s*=/g) ?? []).length !== 1) return ''
  return isWellFormed(xml) ? ownDrawingXml(xml) : ''
}

const DRAWING_PREFIXES = ['w', 'wp', 'a', 'pic', 'r', 'wp14', 'a14', 'w14', 'pic14', 'a16']

function isWellFormed(xml: string): boolean {
  const declared = DRAWING_PREFIXES.filter((p) => !xml.includes(`xmlns:${p}=`))
  const root = `<x ${declared.map((p) => `xmlns:${p}="urn:${p}"`).join(' ')}>${xml}</x>`
  try {
    const doc = new DOMParser().parseFromString(root, 'application/xml')
    return doc.getElementsByTagName('parsererror').length === 0
  } catch {
    return false
  }
}

/** the picture's bytes as a data URL a new picture can be saved from (PNG, JPEG, GIF) */
export async function pictureDataUrl(src: string): Promise<string | null> {
  if (PERSISTABLE_IMAGE_URL.test(src)) return src
  try {
    const blob = await (await fetch(src)).blob()
    if (!/^image\/(?:png|jpeg|gif)$/.test(blob.type)) return null
    return await new Promise<string | null>((resolve) => {
      const reader = new FileReader()
      reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : null)
      reader.onerror = () => resolve(null)
      reader.readAsDataURL(blob)
    })
  } catch {
    return null
  }
}

/** a decoded picture element as PNG bytes: the save keeps PNG, JPEG and GIF only */
export function imgAsPngDataUrl(img: HTMLImageElement | null | undefined): string | null {
  if (!img || !img.naturalWidth || !img.naturalHeight) return null
  const canvas = document.createElement('canvas')
  canvas.width = img.naturalWidth
  canvas.height = img.naturalHeight
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  ctx.drawImage(img, 0, 0)
  try {
    return canvas.toDataURL('image/png')
  } catch {
    return null
  }
}

// a lazily served picture has no bytes in the markup: they are read when it is
// copied and wait here for the paste (this window only, the last copy only)
const copiedLazyBytes = new Map<string, string>()
// the page's decoded element stands in until the read ends, and for bytes a save cannot write
const copiedLazyShown = new Map<string, HTMLImageElement>()

function rememberLazyBytes(
  pictures: { url: string; shownSrc: string }[],
  shownImg: (src: string) => HTMLImageElement | null,
): void {
  copiedLazyBytes.clear()
  copiedLazyShown.clear()
  for (const { url, shownSrc } of pictures) {
    const img = shownImg(shownSrc)
    if (img) copiedLazyShown.set(url, img)
    void pictureDataUrl(url).then((dataUrl) => {
      const bytes = dataUrl ?? imgAsPngDataUrl(copiedLazyShown.get(url))
      if (bytes) copiedLazyBytes.set(url, bytes)
      copiedLazyShown.delete(url)
    })
  }
}

function copiedLazyDataUrl(url: string): string | undefined {
  return copiedLazyBytes.get(url) ?? imgAsPngDataUrl(copiedLazyShown.get(url)) ?? undefined
}

const NUMBERS = [
  'widthPx',
  'heightPx',
  'offsetXEmu',
  'offsetYEmu',
  'wrapDistTopEmu',
  'wrapDistBottomEmu',
  'wrapDistLeftEmu',
  'wrapDistRightEmu',
  'rotDeg',
  'zOrder',
  'zOrderWas',
  'baselineShiftPt',
  'positionHalfPoints',
] as const
const STRINGS = [
  'xml',
  'altText',
  'link',
  'wrap',
  'relV',
  'relH',
  'posH',
  'posV',
  'rawRPr',
] as const
const FLAGS = ['lineCenterV', 'flipH', 'flipV', 'zNormalized'] as const
const RECT_SIDES = ['l', 't', 'r', 'b'] as const

const isNumber = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v)
const isRecord = (v: unknown): v is Attrs =>
  typeof v === 'object' && v !== null && !Array.isArray(v)

/**
 * What a copied picture in a line of text carries beside its bytes, as the
 * `data-image-meta` of its <img>: the display size a picture block's copy
 * carries, and under `runPicture` the drawing and what the page shows of it.
 * A payload too long for the clipboard bridge goes without the drawing.
 */
export function runPictureClipboardMeta(attrs: Attrs): string {
  const picture: Attrs = {}
  for (const key of [...NUMBERS, ...STRINGS]) if (attrs[key] != null) picture[key] = attrs[key]
  for (const key of FLAGS) if (attrs[key]) picture[key] = true
  for (const key of ['border', 'effects', 'fillRect']) if (attrs[key]) picture[key] = attrs[key]
  const meta = (runPicture: Attrs) =>
    JSON.stringify({
      imageWidthPx: attrs.widthPx ?? null,
      imageHeightPx: attrs.heightPx ?? null,
      runPicture,
    })
  const full = meta(picture)
  if (full.length <= MAX_COPY_IMAGE_META_CHARS) return full
  const { xml: _xml, ...plain } = picture
  return meta(plain)
}

function borderOf(v: unknown): { color: string; widthPt: number } | null {
  if (!isRecord(v) || typeof v.color !== 'string' || !isNumber(v.widthPt)) return null
  return /^[0-9A-Fa-f]{6}$/.test(v.color) ? { color: v.color, widthPt: v.widthPt } : null
}

function effectsOf(v: unknown): ImageEffects | null {
  if (!isRecord(v)) return null
  const out: ImageEffects = {}
  if (isNumber(v.bright)) out.bright = v.bright
  if (isNumber(v.contrast)) out.contrast = v.contrast
  if (v.grayscale === true) out.grayscale = true
  if (isNumber(v.biLevelThresh)) out.biLevelThresh = v.biLevelThresh
  const duotone = Array.isArray(v.duotone) ? v.duotone : []
  if (
    duotone.length === 2 &&
    duotone.every((c) => typeof c === 'string' && /^#[0-9a-f]{6}$/i.test(c))
  )
    out.duotone = [duotone[0], duotone[1]]
  return Object.keys(out).length ? out : null
}

function rectOf(v: unknown): { l: number; t: number; r: number; b: number } | null {
  if (!isRecord(v) || !RECT_SIDES.every((side) => isNumber(v[side]))) return null
  return { l: v.l as number, t: v.t as number, r: v.r as number, b: v.b as number }
}

/**
 * The picture a pasted <img> of ours stands for, as docInlineImage attributes:
 * the same picture again as one of its own (see ownDrawingXml). A drawing that
 * cannot come along leaves a plain picture of the same bytes, size, turn and
 * alternative text. False when the element is not a copied picture of a line
 * of text, or its bytes are not ones a save can write.
 */
export function pastedRunPictureAttrs(img: HTMLElement): Attrs | false {
  let meta: unknown
  try {
    meta = JSON.parse(img.getAttribute('data-image-meta') ?? 'null')
  } catch {
    meta = null
  }
  const own = img.hasAttribute('data-inline-image')
  const carried = isRecord(meta) && isRecord(meta.runPicture) ? meta.runPicture : null
  if (!own && !carried) return false
  const src = img.getAttribute('src') ?? ''
  const dataUrl = PERSISTABLE_IMAGE_URL.test(src) ? src : copiedLazyDataUrl(src)
  if (!dataUrl) return false
  const px = (v: string) => (/^[\d.]+px$/.test(v) ? parseFloat(v) : null)
  if (!carried) return { dataUrl, widthPx: px(img.style.width), heightPx: px(img.style.height) }
  const attrs: Attrs = { dataUrl }
  for (const key of NUMBERS) if (isNumber(carried[key])) attrs[key] = carried[key]
  // a link names a target Word fetches when it opens the file: never taken from the clipboard
  for (const key of STRINGS)
    if (key !== 'link' && typeof carried[key] === 'string') attrs[key] = carried[key]
  for (const key of FLAGS) if (carried[key] === true) attrs[key] = true
  const rPr = String(attrs.rawRPr ?? '')
  if (rPr && !(/^<w:rPr>[\s\S]*<\/w:rPr>$/.test(rPr) && isWellFormed(rPr))) delete attrs.rawRPr
  const from = typeof carried.xml === 'string' ? carried.xml : ''
  const xml = pastedDrawingXml(from)
  attrs.xml = xml
  if (xml) {
    attrs.border = borderOf(carried.border)
    attrs.effects = effectsOf(carried.effects)
    attrs.fillRect = rectOf(carried.fillRect)
  } else if (attrs.altText == null && from) {
    attrs.altText = runPictureAltOf(from) || null
  }
  return attrs
}

/** a bare <img> holding its own bytes (a rich source that inlines the bitmap): a picture in the line */
function pastedBitmapAttrs(img: HTMLElement): Attrs | false {
  const src = img.getAttribute('src') ?? ''
  if (!PERSISTABLE_IMAGE_URL.test(src)) return false
  let meta: unknown
  try {
    meta = JSON.parse(img.getAttribute('data-image-meta') ?? 'null')
  } catch {
    meta = null
  }
  // a floating one keeps its own block
  if (isRecord(meta) && typeof meta.imageWrap === 'string' && meta.imageWrap) return false
  const size = (v: unknown, shown: number) => (isNumber(v) ? v : shown || null)
  const shown = img as HTMLImageElement
  return {
    dataUrl: src,
    widthPx: size(isRecord(meta) ? meta.imageWidthPx : null, shown.width),
    heightPx: size(isRecord(meta) ? meta.imageHeightPx : null, shown.height),
  }
}

/** parse rules of a copied picture of a line of text: ours first, and never a picture block in its place */
export const RUN_PICTURE_PARSE_RULES = [
  { tag: 'img[data-inline-image]', getAttrs: (el: HTMLElement) => pastedRunPictureAttrs(el) },
  { tag: 'img[data-image-meta]', getAttrs: (el: HTMLElement) => pastedRunPictureAttrs(el) },
  { tag: 'img[data-inline-image]', ignore: true },
  { tag: 'img[src]', getAttrs: (el: HTMLElement) => pastedBitmapAttrs(el) },
]

/**
 * Copy and cut write a picture in a line of text with its bytes in `src` and
 * its drawing beside it, where the page's own element carries neither.
 */
export function runPictureClipboardPlugin(schema: Schema): Plugin {
  let view: EditorView | null = null
  const shownImg = (src: string): HTMLImageElement | null => {
    for (const img of view?.dom.querySelectorAll<HTMLImageElement>('img.doc-inline-img') ?? [])
      if (img.getAttribute('src') === src) return img
    return null
  }
  const nodes = DOMSerializer.nodesFromSchema(schema)
  const shown = nodes.docInlineImage
  const copied = (node: PmNode) => {
    const spec = shown(node) as unknown as [string, Attrs, ...unknown[]]
    if (node.attrs.rule) return spec
    const img = (spec[0] === 'img' ? spec : spec[2]) as [string, Attrs]
    const dataUrl = String(node.attrs.dataUrl ?? '')
    img[1].src =
      PERSISTABLE_IMAGE_URL.test(dataUrl) || parseLazyMediaUrl(dataUrl)
        ? dataUrl
        : (imgAsPngDataUrl(shownImg(String(img[1].src))) ?? dataUrl)
    img[1]['data-image-meta'] = runPictureClipboardMeta(node.attrs)
    return spec
  }
  return new Plugin({
    key: new PluginKey('runPictureClipboard'),
    view(editorView) {
      view = editorView
      return {
        destroy() {
          view = null
        },
      }
    },
    props: {
      clipboardSerializer: new DOMSerializer(
        {
          ...nodes,
          ...tableClipboardNodes(nodes),
          docInlineImage: (node) => copied(node) as never,
        },
        DOMSerializer.marksFromSchema(schema),
      ),
      transformCopied(slice) {
        const lazy: { url: string; shownSrc: string }[] = []
        slice.content.descendants((node) => {
          const url = String(node.attrs.dataUrl ?? '')
          if (node.type.name === 'docInlineImage' && parseLazyMediaUrl(url))
            // a picture drawn from its vector shows that, not the bitmap it stands for
            lazy.push({ url, shownSrc: pictureDisplaySrc(url, node.attrs.vector) })
        })
        if (lazy.length) rememberLazyBytes(lazy, shownImg)
        return slice
      },
    },
  })
}
