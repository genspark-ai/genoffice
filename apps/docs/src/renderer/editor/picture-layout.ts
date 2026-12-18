import type { Node } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import type { DocsImageLayout } from '../../shared/document-query'
import { hasDeletionRevision } from '../ai/doc-utils'
import { REDACT_MARK } from '../ai/redact'
import { parseLazyMediaUrl } from '@genoffice/docx-engine/lazy-media'
import { blockPictureAnchor, resolveAnchor, runPictureAnchor } from './anchor-geometry'

/** The original-image writer patches one DrawingML picture in place. */
export function canPatchPictureLayoutXml(xml: string | null | undefined): boolean {
  if (
    !xml ||
    (xml.match(/<w:drawing[\s>]/g) ?? []).length !== 1 ||
    (xml.match(/<wp:(?:inline|anchor)[\s>]/g) ?? []).length !== 1 ||
    (xml.match(/<pic:pic[\s>]/g) ?? []).length !== 1 ||
    /<(?:w:pict|w:object|mc:AlternateContent)[\s>]/.test(xml)
  )
    return false
  const anchor = /<wp:anchor\b[^>]*>/.exec(xml)
  if (!anchor) return true
  // Simple absolute positions and bases the block renderer cannot represent
  // must not be presented as accurately editable free-position anchors.
  return (
    !/\bsimplePos\s*=\s*["'](?:1|true)["']/.test(anchor[0]) &&
    /<wp:positionH\b[^>]*\brelativeFrom\s*=\s*["'](?:column|page|margin)["'][^>]*>\s*<wp:(?:align|posOffset)>/.test(
      xml,
    ) &&
    /<wp:positionV\b[^>]*\brelativeFrom\s*=\s*["'](?:paragraph|page|margin|line)["'][^>]*>\s*<wp:(?:align|posOffset)>/.test(
      xml,
    )
  )
}

export function canEditStandalonePicture(node: Node): boolean {
  const a = node.attrs
  if (
    node.type.name !== 'docProtected' ||
    a.blockType !== 'image' ||
    a.decorative ||
    a.brokenImage ||
    !a.imageDataUrl ||
    hasDeletionRevision(node) ||
    a.redact ||
    node.marks.some((mark) => mark.type.name === REDACT_MARK)
  )
    return false
  if (a.docxIndex != null) return a.imageLayoutEditable === true
  // Generated and pasted copies must be materializable by the normal save path.
  return Boolean(
    a.genImage ||
    (dimension(a.imageWidthPx) &&
      dimension(a.imageHeightPx) &&
      (parseLazyMediaUrl(a.imageDataUrl) ||
        /^data:image\/(?:png|jpeg|gif);base64,.+/.test(a.imageDataUrl))),
  )
}

export function canEditBodyPicture(node: Node, depth: number): boolean {
  if (depth === 0) return canEditStandalonePicture(node)
  const a = node.attrs
  return (
    depth === 1 &&
    node.type.name === 'docInlineImage' &&
    a.bodyPicture === true &&
    !!a.dataUrl &&
    !a.rule &&
    !a.redact &&
    !hasDeletionRevision(node) &&
    !node.marks.some((mark) => mark.type.name === REDACT_MARK)
  )
}

export function runPictureWrapPatch(
  previous: string | null,
  wrap: string | null,
): Record<string, unknown> {
  if (wrap && previous) return { wrap }
  return {
    wrap,
    offsetXEmu: null,
    offsetYEmu: null,
    relH: null,
    relV: null,
    posH: null,
    posV: null,
    lineCenterV: false,
  }
}

const pictureFormattingMarks = new Set(['docTextStyle', 'bold', 'italic', 'underline', 'strike'])

/** A picture with its own paragraph can use the page's standalone float layout. */
export function standaloneFloatOf(paragraph: Node): Node | undefined {
  const image = paragraph.firstChild
  if (
    paragraph.type.name !== 'docParagraph' ||
    paragraph.childCount !== 1 ||
    !image ||
    !canEditBodyPicture(image, 1) ||
    image.marks.some((mark) => !pictureFormattingMarks.has(mark.type.name)) ||
    paragraph.attrs.blockRevision ||
    paragraph.attrs.sdtShell ||
    paragraph.attrs.bookmarks ||
    paragraph.attrs.hiddenBookmarks ||
    paragraph.attrs.commentStarts ||
    paragraph.attrs.commentEnds
  )
    return
  const a = image.attrs
  const binary = /^data:(image\/(?:png|jpeg|gif));base64,(.+)$/s.exec(String(a.dataUrl))
  if (!a.standaloneSource && (a.xml || !binary || paragraph.attrs.sectionBoundary)) return
  return image.type.schema.nodes.docProtected.create({
    docxIndex: a.standaloneSource ? paragraph.attrs.docxIndex : null,
    sectionBoundary: paragraph.attrs.sectionBoundary,
    styleId: paragraph.attrs.styleId,
    pageBreakBefore: paragraph.attrs.pageBreakBefore,
    blockType: 'image',
    label: a.label,
    imageDataUrl: a.dataUrl,
    imageWidthPx: a.widthPx,
    imageHeightPx: a.heightPx,
    imageAlign: paragraph.attrs.align,
    imageLayoutEditable: true,
    imageRotDeg: a.rotDeg,
    imageFlipH: a.flipH,
    imageFlipV: a.flipV,
    imageBorder: a.border,
    imageWrap: a.wrap,
    imageOffsetXEmu: a.offsetXEmu,
    imageOffsetYEmu: a.offsetYEmu,
    imageRelH: a.relH,
    imageRelV: a.relV,
    imagePosH: a.posH,
    imagePosV: a.posV,
    imageCrop: a.crop,
    imageFillRect: a.fillRect,
    imageEffects: a.effects,
    imageReplace: a.replaceBytes ? binary : null,
    imageParagraphAttrs: paragraph.attrs,
    imageRunXml: a.xml,
    imageRunProperties: a.rawRPr,
    imageAltText: a.altText,
    imageRunMarks: image.marks.map((mark) => mark.toJSON()),
    genImage: binary
      ? {
          mime: binary[1],
          base64: binary[2],
          widthPx: a.widthPx,
          heightPx: a.heightPx,
          ...(a.altText ? { altText: a.altText } : {}),
        }
      : null,
  })
}

/** An ordinary picture returned to the flow occupies a spot in its paragraph. */
export function inlineParagraphOf(picture: Node): Node | undefined {
  const a = picture.attrs
  if (
    picture.type.name !== 'docProtected' ||
    !canEditStandalonePicture(picture) ||
    a.fieldDisplay ||
    (a.docxIndex != null && !a.imageRunXml)
  )
    return
  const { docParagraph, docInlineImage } = picture.type.schema.nodes
  return docParagraph.create(
    {
      indentLeft: a.imageParagraphIndentLeft,
      indentRight: a.imageParagraphIndentRight,
      indentFirstLine: a.imageParagraphIndentFirstLine,
      spaceBefore: a.imageParagraphSpaceBefore,
      spaceAfter: a.imageParagraphSpaceAfter,
      lineRule: a.imageParagraphLineRule,
      lineRawTwips: a.imageParagraphLineTwips,
      ...a.imageParagraphAttrs,
      docxIndex: a.docxIndex,
      sectionBoundary: a.sectionBoundary,
      styleId: a.styleId,
      pageBreakBefore: a.pageBreakBefore,
      align: a.imageAlign,
    },
    docInlineImage.create(
      {
        bodyPicture: true,
        standaloneSource: a.docxIndex != null,
        dataUrl: a.imageDataUrl,
        widthPx: a.imageWidthPx,
        heightPx: a.imageHeightPx,
        xml: a.imageRunXml ?? '',
        replaceBytes: !!a.imageReplace,
        rawRPr: a.imageRunProperties,
        altText: a.imageAltText ?? a.genImage?.altText ?? null,
        rotDeg: a.imageRotDeg,
        flipH: a.imageFlipH,
        flipV: a.imageFlipV,
        pictureTransformEdited: true,
        border: a.imageBorder,
        crop: a.imageCrop,
        fillRect: a.imageFillRect,
        effects: a.imageEffects,
      },
      null,
      a.imageRunMarks?.map((mark: unknown) => picture.type.schema.markFromJSON(mark)),
    ),
  )
}

export function standalonePictureWrapPatch(wrap: string | null): Record<string, unknown> {
  return wrap === null
    ? {
        imageWrap: null,
        imagePosH: null,
        imagePosV: null,
        imageOffsetXEmu: null,
        imageOffsetYEmu: null,
        imageRelH: null,
        imageRelV: null,
      }
    : { imageWrap: wrap }
}

/** Numeric positioning replaces presets but does not move the anchor paragraph. */
export function standalonePictureOffsetPatch(xEmu: number, yEmu: number): Record<string, unknown> {
  return { imageOffsetXEmu: xEmu, imageOffsetYEmu: yEmu, imagePosH: null, imagePosV: null }
}

function dimension(value: unknown): number | null {
  return typeof value === 'number' && Number.isFinite(value) && value > 0 ? value : null
}

/** Layout metadata is independent of media bytes, the viewport and zoom. */
export function describePictureLayout(node: Node): DocsImageLayout {
  const a = node.attrs
  const standalone = node.type.name === 'docProtected'
  const wrap = ((standalone ? a.imageWrap : a.wrap) as string | null) ?? null
  const anchor = standalone ? blockPictureAnchor(a) : runPictureAnchor(a)
  const position = wrap ? resolveAnchor(anchor, {}, { kind: 'body', surface: 'editor' }) : null
  const align = standalone ? a.imageAlign : null
  return {
    widthPx: dimension(standalone ? a.imageWidthPx : a.widthPx),
    heightPx: dimension(standalone ? a.imageHeightPx : a.heightPx),
    unit: 'px',
    mode: wrap ? 'floating' : 'inline',
    wrap,
    align: align === 'left' || align === 'center' || align === 'right' ? align : null,
    position: position && {
      horizontal: {
        relativeTo: position.xOrigin,
        offsetPx: Number.isFinite(position.x) ? position.x : null,
        alignment: position.xAlign,
      },
      vertical: {
        relativeTo: position.yOrigin,
        offsetPx: Number.isFinite(position.y) ? position.y : null,
        alignment: position.yAlign,
      },
    },
  }
}

const IMAGE_REPRESENTATIONS = 'imageRepresentations'

interface ImageRepresentation {
  step: number
  from: number
  to: number
  type: string
}

/** Preserve the addressed picture through a wrap change in the same batch. */
export function replacePictureRepresentation(
  tr: Transaction,
  from: number,
  to: number,
  node: Node,
) {
  const changes: ImageRepresentation[] = tr.getMeta(IMAGE_REPRESENTATIONS) ?? []
  const inline = node.type.name === 'docParagraph'
  changes.push({
    step: tr.steps.length,
    from: inline ? from : from + 1,
    to: inline ? from + 1 : from,
    type: inline ? 'docInlineImage' : 'docProtected',
  })
  tr.replaceWith(from, to, node).setMeta(IMAGE_REPRESENTATIONS, changes)
}

export function mapPictureRange(
  tr: Transaction,
  range: { from: number; to: number },
  type: string,
  picture: boolean,
  start = 0,
  end = tr.steps.length,
  trackOccurrence = false,
) {
  let { from, to } = range
  const representations: ImageRepresentation[] = picture
    ? (tr.getMeta(IMAGE_REPRESENTATIONS) ?? [])
    : []
  for (const change of representations) {
    if (change.step < start || change.step >= end) continue
    const prefix = tr.mapping.slice(start, change.step)
    const left = prefix.mapResult(from, 1)
    const right = prefix.mapResult(to, -1)
    if (
      left.deletedAcross ||
      right.deletedAcross ||
      left.pos >= right.pos ||
      (trackOccurrence && (left.deleted || right.deleted))
    )
      return
    if (left.pos === change.from && right.pos === change.from + 1) {
      from = change.to
      to = change.to + 1
      type = change.type
      start = change.step + 1
    }
  }
  const suffix = tr.mapping.slice(start, end)
  const left = suffix.mapResult(from, 1)
  const right = suffix.mapResult(to, -1)
  if (
    left.deletedAcross ||
    right.deletedAcross ||
    left.pos >= right.pos ||
    (trackOccurrence && (left.deleted || right.deleted))
  )
    return
  return { from: left.pos, to: right.pos, type }
}
