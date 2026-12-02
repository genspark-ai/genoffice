/**
 * SmartArt (simplified) — instead of writing real diagram parts (the
 * data/layout/colors/quickStyle quartet is too heavy), generate a <p:grpSp> shape
 * group from a preset layout; it is freely editable and is just a plain shape group
 * in PowerPoint.
 *
 * Supported layouts: list (vertical list) / process (horizontal flow) / cycle /
 * hierarchy / pyramid / matrix / venn.
 */
import type { EmuRect, Paragraph, Slide } from './types'
import { creationIdXml, escapeXmlAttr, escapeXmlText } from './xml-utils'
import { appendRawElements, materializeSlide, type OpenedPptx } from './index'
import { deleteElement, nextCNvPrId } from './insert'
import {
  layoutShapes,
  type SmartArtChildShape,
  type SmartArtItem,
  type SmartArtLayout,
  type SmartArtNode,
} from './smartart-layout'

export type { SmartArtItem, SmartArtLayout, SmartArtNode } from './smartart-layout'

export interface NewSmartArtOptions {
  layout: SmartArtLayout
  /** One node per item, in order; nested items become tree levels (hierarchy) or bullets */
  items: SmartArtItem[]
  offset: EmuRect
  /** Group rotation, 1/60000 degree */
  rot?: number
}

const WHITE = '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'

const textWithBreaks = (text: string, rPr: string): string =>
  text
    .split('\n')
    .map((part) => `<a:r>${rPr}<a:t>${escapeXmlText(part)}</a:t></a:r>`)
    .join(`<a:br>${rPr}</a:br>`)

/** Fragment for a single child shape (in child coordinate space). */
function childSpXml(id: number, s: SmartArtChildShape): string {
  const size = s.fontSize ?? 14
  const titleRPr = `<a:rPr sz="${Math.round(size * 100)}" b="1">${WHITE}</a:rPr>`
  const bulletRPr = `<a:rPr sz="${Math.round(Math.max(size - 2, 8) * 100)}">${WHITE}</a:rPr>`
  // centered, without a hanging indent: a left edge would run under a chevron's notch or outside an ellipse
  const bullets = (s.bullets ?? [])
    .map(
      (b) =>
        `<a:p><a:pPr marL="0" indent="0" lvl="${Math.min(b.level, 8)}" algn="ctr">` +
        `<a:buChar char="\u2022"/></a:pPr>${textWithBreaks(b.text, bulletRPr)}</a:p>`,
    )
    .join('')
  const para = s.text
    ? `<a:p><a:pPr algn="ctr"/>${textWithBreaks(s.text, titleRPr)}</a:p>${bullets}`
    : '<a:p/>'
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeXmlAttr(`SmartShape ${id}`)}"/>` +
    '<p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    `<p:spPr><a:xfrm><a:off x="${s.box.x}" y="${s.box.y}"/><a:ext cx="${s.box.cx}" cy="${s.box.cy}"/></a:xfrm>` +
    `<a:prstGeom prst="${s.prst}"><a:avLst/></a:prstGeom>` +
    `<a:solidFill><a:srgbClr val="${s.color}">` +
    (s.alpha != null && s.alpha < 1 ? `<a:alpha val="${Math.round(s.alpha * 100000)}"/>` : '') +
    '</a:srgbClr></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr wrap="square" anchor="ctr" rtlCol="0"><a:normAutofit/></a:bodyPr>' +
    `<a:lstStyle/>${para}</p:txBody></p:sp>`
  )
}

/** Build the grpSp group fragment. */
export function buildSmartArtXml(slide: Slide, opts: NewSmartArtOptions): string {
  const baseId = nextCNvPrId(slide)
  const o = opts.offset
  const shapes = layoutShapes(opts.layout, opts.items, o.cx, o.cy)
  const children = shapes.map((s, i) => childSpXml(baseId + 1 + i, s)).join('')
  return (
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${baseId}" name="SmartArt ${baseId}">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    `<p:grpSpPr><a:xfrm${opts.rot ? ` rot="${Math.round(opts.rot)}"` : ''}><a:off x="${o.x}" y="${o.y}"/><a:ext cx="${o.cx}" cy="${o.cy}"/>` +
    `<a:chOff x="0" y="0"/><a:chExt cx="${o.cx}" cy="${o.cy}"/></a:xfrm></p:grpSpPr>` +
    `${children}</p:grpSp>`
  )
}

/** Insert SmartArt (shape-group version): append + reparse, returning the new slide and element id. */
export function addSmartArt(
  opened: OpenedPptx,
  slideIndex: number,
  opts: NewSmartArtOptions,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide || !opts.items.length) return null
  const r = appendRawElements(opened, slideIndex, [buildSmartArtXml(slide, opts)])
  return r ? { slide: r.slide, elementId: r.elementIds[r.elementIds.length - 1]! } : null
}

/** Paragraphs to items: the indent level nests a paragraph under the nearest shallower one; empty paragraphs are skipped. */
export function smartArtItemsFromParagraphs(paragraphs: Paragraph[]): SmartArtNode[] {
  const roots: SmartArtNode[] = []
  const stack: Array<{ level: number; node: SmartArtNode }> = []
  for (const p of paragraphs) {
    const text = p.runs
      .map((r) => r.text)
      .join('')
      .trim()
    if (!text) continue
    const level = p.level ?? 0
    while (stack.length && stack[stack.length - 1]!.level >= level) stack.pop()
    const node: SmartArtNode = { text }
    const parent = stack[stack.length - 1]?.node
    if (parent) (parent.children ??= []).push(node)
    else roots.push(node)
    stack.push({ level, node })
  }
  return roots
}

/**
 * Convert to SmartArt: the text shape's paragraphs become the items of a shape
 * group that takes the shape's frame, rotation and z-order; the shape is removed.
 */
export function convertTextToSmartArt(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  layout: SmartArtLayout,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  const idx = slide ? slide.elements.findIndex((e) => e.id === elementId) : -1
  const el = slide?.elements[idx]
  if (!slide || !el || (el.type !== 'text' && el.type !== 'shape') || !el.text) return null
  const items = smartArtItemsFromParagraphs(el.text.paragraphs)
  const { offset, rot } = el.transform
  if (!items.length || offset.cx <= 0 || offset.cy <= 0) return null
  const xml = buildSmartArtXml(slide, { layout, items, offset, rot })
  if (!deleteElement(opened, slide, el.id)) return null
  slide.elements.splice(idx, 0, {
    id: `rawnew_${idx}`,
    type: 'passthrough',
    kind: 'unknown',
    anchor: { spIndex: idx, originalXml: xml, range: [0, 0] },
    transform: { offset: { x: 0, y: 0, cx: 0, cy: 0 }, rot: 0, flipH: false, flipV: false },
  })
  slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  const group = fresh?.elements[idx]
  return fresh && group?.type === 'group' ? { slide: fresh, elementId: group.id } : null
}
