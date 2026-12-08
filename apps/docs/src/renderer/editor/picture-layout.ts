import type { Node } from '@tiptap/pm/model'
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
