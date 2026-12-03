/**
 * Insert > Object from a file: the file is embedded whole as a package part of
 * the slide and a graphicFrame holds <p:oleObj> with the picture PowerPoint
 * shows until the object is opened: its icon (showAsIcon), or its content.
 */
import type { EmuRect, Slide, SlideElement } from './types'
import { escapeXmlAttr } from './xml-utils'
import { resolveTarget } from './zip'
import {
  appendRawElements,
  cleanupSupersededSlideResources,
  materializeSlide,
  patchedElementXml,
  patchSlideXml,
  type OpenedPptx,
} from './index'
import { nextCNvPrId } from './insert'
import JSZip from 'jszip'
import { appendRels, ensureDefaultContentType, newMediaPart } from './media-insert'
import { createBlankPptx } from './blank'

const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const OLE_URI = 'http://schemas.openxmlformats.org/presentationml/2006/ole'

const OOXML = 'application/vnd.openxmlformats-officedocument'

/**
 * The Office files that embed whole, with what PowerPoint calls each. A file
 * of the 2007 formats is a package part; a 97-2003 file is an OLE compound
 * file already and sits behind an oleObject relationship.
 */
export const OLE_PACKAGE_KINDS = {
  docx: {
    progId: 'Word.Document.12',
    part: 'Microsoft_Word_Document',
    name: 'Document',
    mime: `${OOXML}.wordprocessingml.document`,
    rel: 'package',
  },
  docm: {
    progId: 'Word.DocumentMacroEnabled.12',
    part: 'Microsoft_Word_Macro-Enabled_Document',
    name: 'Macro-Enabled Document',
    mime: 'application/vnd.ms-word.document.macroEnabled.12',
    rel: 'package',
  },
  doc: {
    progId: 'Word.Document.8',
    part: 'Microsoft_Word_97_-_2003_Document',
    name: 'Document',
    mime: 'application/msword',
    rel: 'oleObject',
  },
  xlsx: {
    progId: 'Excel.Sheet.12',
    part: 'Microsoft_Excel_Worksheet',
    name: 'Worksheet',
    mime: `${OOXML}.spreadsheetml.sheet`,
    rel: 'package',
  },
  xlsm: {
    progId: 'Excel.SheetMacroEnabled.12',
    part: 'Microsoft_Excel_Macro-Enabled_Worksheet',
    name: 'Macro-Enabled Worksheet',
    mime: 'application/vnd.ms-excel.sheet.macroEnabled.12',
    rel: 'package',
  },
  xlsb: {
    progId: 'Excel.SheetBinaryMacroEnabled.12',
    part: 'Microsoft_Excel_Binary_Worksheet',
    name: 'Binary Worksheet',
    mime: 'application/vnd.ms-excel.sheet.binary.macroEnabled.12',
    rel: 'package',
  },
  xls: {
    progId: 'Excel.Sheet.8',
    part: 'Microsoft_Excel_97-2003_Worksheet',
    name: 'Worksheet',
    mime: 'application/vnd.ms-excel',
    rel: 'oleObject',
  },
  pptx: {
    progId: 'PowerPoint.Show.12',
    part: 'Microsoft_PowerPoint_Presentation',
    name: 'Presentation',
    mime: `${OOXML}.presentationml.presentation`,
    rel: 'package',
  },
  pptm: {
    progId: 'PowerPoint.ShowMacroEnabled.12',
    part: 'Microsoft_PowerPoint_Macro-Enabled_Presentation',
    name: 'Macro-Enabled Presentation',
    mime: 'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
    rel: 'package',
  },
  ppt: {
    progId: 'PowerPoint.Show.8',
    part: 'Microsoft_PowerPoint_97-2003_Presentation',
    name: 'Presentation',
    mime: 'application/vnd.ms-powerpoint',
    rel: 'oleObject',
  },
} as const

export type OlePackageExt = keyof typeof OLE_PACKAGE_KINDS

/**
 * Any other file: a Package object, the file inside a compound file of its own
 * (`bin`) that only ever shows as an icon.
 */
const PACKAGE_OBJECT = {
  progId: 'Package',
  part: 'oleObject',
  name: 'Packager Shell Object',
  mime: `${OOXML}.oleObject`,
  rel: 'oleObject',
} as const
export type OleObjectExt = OlePackageExt | 'bin'

const oleKind = (ext: string) =>
  ext === 'bin' ? PACKAGE_OBJECT : isOlePackageExt(ext) ? OLE_PACKAGE_KINDS[ext] : null

export const isOlePackageExt = (ext: string): ext is OlePackageExt =>
  Object.hasOwn(OLE_PACKAGE_KINDS, ext)

/** The kinds Insert > Object can make from nothing */
export const NEW_OLE_EXTS = ['docx', 'xlsx', 'pptx'] as const
export type NewOleExt = (typeof NEW_OLE_EXTS)[number]

const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const rootRels = (target: string) =>
  `${XML_HEAD}<Relationships xmlns="${PKG_RELS}"><Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="${target}"/></Relationships>`
const contentTypes = (overrides: string) =>
  `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  `<Default Extension="xml" ContentType="application/xml"/>${overrides}</Types>`

/** An empty file of the kind, for Insert > Object's new object: the smallest package its app opens. */
export async function blankOlePackage(ext: NewOleExt): Promise<Uint8Array> {
  if (ext === 'pptx') return createBlankPptx()
  const zip = new JSZip()
  if (ext === 'docx') {
    zip.file(
      '[Content_Types].xml',
      contentTypes(
        `<Override PartName="/word/document.xml" ContentType="${OOXML}.wordprocessingml.document.main+xml"/>`,
      ),
    )
    zip.file('_rels/.rels', rootRels('word/document.xml'))
    zip.file(
      'word/document.xml',
      `${XML_HEAD}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    )
  } else {
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    zip.file(
      '[Content_Types].xml',
      contentTypes(
        `<Override PartName="/xl/workbook.xml" ContentType="${OOXML}.spreadsheetml.sheet.main+xml"/>` +
          `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${OOXML}.spreadsheetml.worksheet+xml"/>`,
      ),
    )
    zip.file('_rels/.rels', rootRels('xl/workbook.xml'))
    zip.file(
      'xl/workbook.xml',
      `${XML_HEAD}<workbook xmlns="${main}" xmlns:r="${R_NS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    )
    zip.file(
      'xl/_rels/workbook.xml.rels',
      `${XML_HEAD}<Relationships xmlns="${PKG_RELS}"><Relationship Id="rId1" Type="${R_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    )
    zip.file(
      'xl/worksheets/sheet1.xml',
      `${XML_HEAD}<worksheet xmlns="${main}"><sheetData/></worksheet>`,
    )
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

export interface NewOleObjectOptions {
  /** the file, or for `bin` the compound file of the Package object holding it */
  bytes: Uint8Array
  ext: OleObjectExt
  /** the picture (PNG) drawn in the frame: the icon, or with `content` the file's first page */
  icon: Uint8Array
  offset: EmuRect
  /** the object shows its content, not an icon; the picture's size before any scaling, in EMU */
  content?: { cx: number; cy: number }
}

export function addOleObject(
  opened: OpenedPptx,
  slideIndex: number,
  opts: NewOleObjectOptions,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  const kind = oleKind(opts.ext)
  if (!slide || !kind || (opts.ext === 'bin' && opts.content)) return null
  const { archive } = opened
  let n = 0
  const partPath = () => `ppt/embeddings/${kind.part}${n || ''}.${opts.ext}`
  while (archive.entries.has(partPath())) n++
  archive.entries.set(partPath(), opts.bytes)
  ensureDefaultContentType(opened, opts.ext, kind.mime)
  const iconPath = newMediaPart(opened, 'image', 'png', opts.icon)
  ensureDefaultContentType(opened, 'png', 'image/png')
  const [objRId, iconRId] = appendRels(opened, slide, [
    { type: `${R_NS}/${kind.rel}`, target: `../embeddings/${partPath().split('/').pop()}` },
    { type: `${R_NS}/image`, target: `../media/${iconPath.split('/').pop()}` },
  ]) as [string, string]

  const id = nextCNvPrId(slide)
  const o = opts.offset
  const img = opts.content ?? o
  const xfrm = `<a:off x="${o.x}" y="${o.y}"/><a:ext cx="${o.cx}" cy="${o.cy}"/>`
  const xml =
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Object ${id}"/>` +
    '<p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
    `<p:xfrm>${xfrm}</p:xfrm>` +
    `<a:graphic><a:graphicData uri="${OLE_URI}">` +
    `<p:oleObj xmlns:r="${R_NS}" name="${escapeXmlAttr(kind.name)}" ${opts.content ? '' : 'showAsIcon="1" '}r:id="${objRId}" imgW="${img.cx}" imgH="${img.cy}" progId="${kind.progId}">` +
    '<p:embed/>' +
    '<p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
    `<p:blipFill><a:blip r:embed="${iconRId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr><a:xfrm>${xfrm}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>` +
    '</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>'
  const r = appendRawElements(opened, slideIndex, [xml])
  return r ? { slide: r.slide, elementId: r.elementIds[r.elementIds.length - 1]! } : null
}

/** The embedded file's part when the object is one of the Office kinds above (by its progId and extension). */
function olePackagePart(
  opened: OpenedPptx,
  slide: Slide,
  el: SlideElement,
): { part: string; ext: OleObjectExt } | null {
  const tag = /<p:oleObj\b[^>]*>/.exec(patchedElementXml(el))?.[0]
  const rId = tag && /\br:id="([^"]+)"/.exec(tag)?.[1]
  const progId = tag && /\bprogId="([^"]+)"/.exec(tag)?.[1]
  const rel = rId ? opened.archive.readRels(slide.path).get(rId) : undefined
  if (!rel || rel.targetMode === 'External') return null
  const part = resolveTarget(slide.path, rel.target)
  const ext = part.split('.').pop()!.toLowerCase()
  const kind = oleKind(ext)
  if (!kind || kind.progId !== progId || !rel.type.endsWith(`/${kind.rel}`)) return null
  return opened.archive.entries.has(part) ? { part, ext: ext as OleObjectExt } : null
}

/**
 * The file embedded in an OLE object when it is one of the Office kinds above, or
 * (`bin`) the compound file of a Package object; null for anything else.
 */
export function readOlePackage(
  opened: OpenedPptx,
  slide: Slide,
  el: SlideElement,
): { bytes: Uint8Array; ext: OleObjectExt } | null {
  const found = olePackagePart(opened, slide, el)
  if (!found) return null
  return { bytes: new Uint8Array(opened.archive.entries.get(found.part)!), ext: found.ext }
}

/** The object's picture as content (no showAsIcon) after an edit: PNG and its unscaled size in EMU. */
export interface OlePreview {
  png: Uint8Array
  cx: number
  cy: number
}

const OLE_TAG = /<p:oleObj\b[^>]*>/

/** Whether the object is drawn as its content, which a write-back of its file redraws. */
export function oleShowsContent(el: SlideElement): boolean {
  const tag = OLE_TAG.exec(patchedElementXml(el))?.[0]
  return !!tag && !/\bshowAsIcon="(?:1|true)"/.test(tag)
}

const attrNum = (tag: string, name: string): number =>
  Number(new RegExp(`\\b${name}="(\\d+)"`).exec(tag)?.[1] ?? 0)

/**
 * The frame's XML with the new picture in it. The frame keeps the scale it was
 * shown at (frame size over imgW/imgH), so content that grew makes the object
 * grow, as it does when PowerPoint takes an edited object back.
 */
function retargetOlePreview(xml: string, rId: string, preview: OlePreview): string | null {
  const tag = OLE_TAG.exec(xml)?.[0]
  const frame = /<p:xfrm\b[^>]*>[\s\S]*?<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(xml)
  if (!tag || !frame || !/<p:pic>[\s\S]*<a:blip\b[^>]*\br:embed="/.test(xml)) return null
  const [oldW, oldH] = [attrNum(tag, 'imgW'), attrNum(tag, 'imgH')]
  const cx = Math.max(1, Math.round(oldW ? (Number(frame[1]) / oldW) * preview.cx : preview.cx))
  const cy = Math.max(1, Math.round(oldH ? (Number(frame[2]) / oldH) * preview.cy : preview.cy))
  const size = (attrs: string, name: string, value: number) =>
    new RegExp(`\\b${name}="`).test(attrs)
      ? attrs.replace(new RegExp(`\\b${name}="[^"]*"`), `${name}="${value}"`)
      : attrs.replace(/^<p:oleObj\b/, `<p:oleObj ${name}="${value}"`)
  const ext = `<a:ext cx="${cx}" cy="${cy}"/>`
  return xml
    .replace(new RegExp(OLE_TAG, 'g'), (t) => size(size(t, 'imgW', preview.cx), 'imgH', preview.cy))
    .replace(/(<a:blip\b[^>]*\br:embed=")[^"]*"/, `$1${rId}"`)
    .replace(/(<p:xfrm\b[^>]*>[\s\S]*?)<a:ext cx="\d+" cy="\d+"\/>/, `$1${ext}`)
    .replace(/(<p:spPr\b[^>]*>\s*<a:xfrm\b[^>]*>[\s\S]*?)<a:ext cx="\d+" cy="\d+"\/>/, `$1${ext}`)
}

/**
 * The embedded file replaced by an edited copy of it (what its app saved). The
 * part and the object stay as they are, except that every object shown as content
 * that holds this part takes `preview` as its new picture (its slide is re-read
 * then: element ids change). False when nothing changes or the object is not one
 * of the Office kinds.
 */
export function setOleObjectData(
  opened: OpenedPptx,
  slide: Slide,
  el: SlideElement,
  bytes: Uint8Array,
  preview?: OlePreview,
): boolean {
  const found = olePackagePart(opened, slide, el)
  if (!found || found.ext === 'bin' || bytes.length === 0) return false
  const now = opened.archive.entries.get(found.part)!
  if (now.length === bytes.length && Buffer.from(now).equals(Buffer.from(bytes))) return false
  opened.archive.entries.set(found.part, Buffer.from(bytes))
  slide.structureDirty = true
  if (!preview) return true
  // a duplicated slide shares the part: every object drawn from it is redrawn
  let media: string | undefined
  for (const [index, owner] of [...opened.deck.slides].entries()) {
    const shown = owner.elements.flatMap((x) => {
      if (x.type !== 'passthrough' || x.kind !== 'ole' || !oleShowsContent(x)) return []
      if (olePackagePart(opened, owner, x)?.part !== found.part) return []
      const xml = patchedElementXml(x)
      return retargetOlePreview(xml, '', preview) == null ? [] : [{ x, xml }]
    })
    if (!shown.length) continue
    const previousXml = patchSlideXml(owner)
    if (!media) {
      media = newMediaPart(opened, 'image', 'png', preview.png)
      ensureDefaultContentType(opened, 'png', 'image/png')
    }
    const [rId] = appendRels(opened, owner, [
      { type: `${R_NS}/image`, target: `../media/${media.split('/').pop()}` },
    ]) as [string]
    for (const { x, xml } of shown) {
      x.anchor = { ...x.anchor, originalXml: retargetOlePreview(xml, rId, preview)! }
      x.dirty = x.dirtyTransform = false
    }
    owner.structureDirty = true
    cleanupSupersededSlideResources(opened, owner, previousXml, patchSlideXml(owner))
    materializeSlide(opened, index)
  }
  return true
}
