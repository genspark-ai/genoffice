/**
 * Parse one slide → Slide element tree.
 *
 * Semantic parsing uses fast-xml-parser; byte-fidelity anchors come from scanSlide
 * (one-to-one in top-level shape order). Phase 1 supports: text boxes / pictures /
 * simple shapes; everything else → passthrough.
 */
import { namedActionOf } from './named-action'
import { XMLParser } from 'fast-xml-parser'
import { layoutHierTree, parseHierConstraints } from './dgm-hier'
import { scanSlide, type SpElement } from './scan'
import { ommlToText } from './omml-text'
import { tableRowGridCols } from './table-grid'
import {
  type EaScript,
  type Theme,
  eaScriptOfLang,
  resolveFontRef,
  csScriptOfText,
  resolveSchemeColor,
  themeWithOverride,
} from './theme'
import { resolveColorNode as resolveColorNodeShared } from './color'
import {
  resolvePlaceholderPresetGeom,
  resolvePlaceholderTransform,
  resolvePlaceholderAnchor,
  resolvePlaceholderAnchorCtr,
  resolvePlaceholderInsets,
  resolvePlaceholderFillSpPr,
  parseLstStyleLevels,
  parseDefRPrStyle,
  placeholderStyleChain,
  mergeTextStyleChain,
  type PlaceholderMap,
  type MasterTextStyles,
  type TextStyleLevels,
  type LevelTextStyle,
  MAX_AUTO_NUM_START,
} from './placeholder'
import type {
  RunStyleSource,
  Slide,
  SlideElement,
  TextElement,
  PictureElement,
  PassthroughElement,
  GroupElement,
  Transform,
  TextBody,
  Paragraph,
  ParagraphDefaultRunProps,
  TextRun,
  Fill,
  Stroke,
  ArrowEnd,
  ArrowEndSize,
  ShadowEffect,
  ByteAnchor,
  TableElement,
  TableCell,
  TableCellBorders,
  ChartElement,
  EmuRect,
} from './types'
import { COORD_MAX } from './generate'
import { parseChartXml } from './chart'
import { readForeignDiagram } from './dgm-foreign'
import { layDiagramOut } from './dgm-nodes'
import { dgmBaseId, dgmPartId, ownDgmLayout, ownDgmLayoutVersion, readDgmItems } from './dgm-model'
import { parseChartExXml } from './chartex'
import { parseCustGeom } from './custgeom'
import {
  resolveTableStyle,
  cellPartStyle,
  cellStyleBorders,
  type TablePartStyle,
  type TableStyleFlags,
} from './table-style'
import {
  decodeNumericCharRefs,
  escapeXmlText,
  isObjectBlock,
  percentFraction,
  percentPoints,
} from './xml-utils'

export { isObjectBlock }
import { readRedactLabel } from './redaction-xml'
import { parseInkml } from './ink'
import { originalPictureRid, readImageEffects } from './picture-format'

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  // Text fidelity: no trim (leading/trailing spaces in runs matter, e.g. "bold word " + following text),
  // no numeric coercion of tag values (otherwise <a:t>2026</a:t> becomes a number and downstream string reads lose characters)
  trimValues: false,
  parseTagValue: false,
  // Order preservation is not the point (semantic tree); keep array structure for multiple runs/paragraphs
  isArray: (name) =>
    [
      'a:p',
      'a:r',
      'a:br',
      'a:fld',
      'p:sp',
      'p:pic',
      'p:graphicFrame',
      'p:grpSp',
      'p:cxnSp',
      'a:tr',
      'a:tc',
      'a:gridCol',
    ].includes(name),
  // spTree children nested in groups also need arrays (covered above)
})

const EMU_PER_PT = 12700

/** <a:bodyPr> inset defaults (EMU): 0.1" left/right, 0.05" top/bottom. */
export const DEFAULT_BODY_INSETS = { l: 91440, t: 45720, r: 91440, b: 45720 }

export interface ParseContext {
  theme?: Theme
  /** Effective fill of the enclosing group (<a:grpFill/> in a child resolves to this) */
  groupFill?: Fill
  /** Placeholder color for resolving style ref templates (value substituted for schemeClr val="phClr") */
  phClr?: string
  /** Media rId → zip path, for picture parsing */
  mediaRels?: Map<string, string>
  /** Hyperlink rId → resolved target: external url, or "slide:N" (0-based) for slide jumps */
  hlinkRels?: Map<string, string>
  /** Chart rId → chartN.xml content (chart part referenced by a graphicFrame) */
  chartXmls?: Map<string, string>
  /** Chart rId → chartUserShapes drawing content (user-drawn overlays on the chart) */
  chartUserShapes?: Map<string, string>
  /** Audio/video rId → media zip path or external URL (r:link of videoFile/audioFile) */
  avRels?: Map<string, { target: string; external?: boolean }>
  /** 3D model rId → .glb zip path (am3d:model3d r:embed) */
  model3dRels?: Map<string, string>
  /** Ink rId → InkML part content (p:contentPart r:id) */
  inkParts?: Map<string, string>
  /** SmartArt: diagramData rId (dgm:relIds@r:dm) → data part content (fallback layout without a drawing part) */
  diagramDatas?: Map<string, string>
  /** SmartArt: diagramData rId (dgm:relIds@r:dm) → prerendered drawing part content */
  diagramDrawings?: Map<string, string>
  /** SmartArt: diagramLayout rId (dgm:relIds@r:lo) → layout definition part content */
  diagramLayouts?: Map<string, string>
  /** SmartArt: diagramColors rId (dgm:relIds@r:cs) → color definition part content */
  diagramColors?: Map<string, string>
  /** SmartArt: diagramQuickStyle rId (dgm:relIds@r:qs) → quick style part content */
  diagramQuickStyles?: Map<string, string>
  /** Placeholder geometry inheritance table: from the slideLayout (read-only) */
  layoutPlaceholders?: PlaceholderMap
  /** Placeholder geometry inheritance table: from the slideMaster (read-only, fallback when the layout lacks it) */
  masterPlaceholders?: PlaceholderMap
  /** master <p:txStyles> text style defaults (title/body/other families) */
  masterTextStyles?: MasterTextStyles
  /** presentation.xml <p:defaultTextStyle>: base defaults for every non-placeholder shape */
  defaultTextStyle?: TextStyleLevels
  /** Full layout XML (read-only, for background inheritance) */
  layoutBg?: string
  /** Full master XML (read-only, background inheritance fallback) */
  masterBg?: string
  /** Layout/master part image rels (blip rIds in inherited backgrounds live in those parts) */
  layoutMediaRels?: Map<string, string>
  masterMediaRels?: Map<string, string>
  /** Theme part image rels (blip rIds inside fmtScheme fill templates live in the theme part) */
  themeMediaRels?: Map<string, string>
  /** Chart rId → that chart part's own image rels (for chart background picture fills) */
  chartMediaRels?: Map<string, Map<string, string>>
  /** Chart rIds whose part has a Microsoft chartStyle companion (modern gray label defaults) */
  chartStyleRels?: Set<string>
  /** chart rId → its themeOverride part XML (chart-local clrScheme/fontScheme) */
  chartThemeOverrides?: Map<string, string>
  /** Diagram data rId → the drawing part's own image rels (SmartArt picture fills) */
  diagramMediaRels?: Map<string, Map<string, string>>
  /** Diagram data rId → the data part's own image rels (the pictures of a diagram this app lays out) */
  diagramDataMediaRels?: Map<string, Map<string, string>>
  /** ppt/tableStyles.xml source (table style definitions, read-only) */
  tableStyles?: string
  /** Legacy VML previews: oleObj spid → preview image zip path (v:shape/v:imagedata) */
  vmlPreviews?: Map<string, string>
}

export interface SlideParseInput {
  path: string
  slideXml: string
  layoutPath?: string
  masterPath?: string
  ctx: ParseContext
}

let uidCounter = 0
function uid(prefix: string): string {
  return `${prefix}_${(uidCounter++).toString(36)}`
}

export function parseSlide(input: SlideParseInput): Slide {
  const { slideXml, path, layoutPath, masterPath, ctx } = input
  const scan = scanSlide(slideXml)

  // Parse each shape's XML fragment with fast-xml-parser (independent parses, naturally aligned with scan order)
  const elements: SlideElement[] = []
  // The slide's own <p:spTree> children spent no budget at all, so a slide carrying a
  // million top-level shapes built a million model elements. They now share the budget
  // the group path already spends on p:grpSp descendants (MAX_GROUP_DESCENDANTS); the
  // surplus stays one byte-preserving passthrough, so a save replays it verbatim.
  const withinBudget = scan.elements.slice(0, MAX_GROUP_DESCENDANTS)
  withinBudget.forEach((sp, idx) => {
    const fragXml = slideXml.slice(sp.start, sp.end)
    const anchor: ByteAnchor = {
      spIndex: idx,
      originalXml: fragXml,
      range: [sp.start, sp.end],
      ...(sp.gapAfter ? { gapAfter: sp.gapAfter } : {}),
    }
    const el = parseShapeFragment(sp, fragXml, anchor, ctx)
    if (el) elements.push(el)
  })
  const surplus = scan.elements.slice(MAX_GROUP_DESCENDANTS)
  if (surplus.length > 0) {
    const first = surplus[0]!
    const last = surplus[surplus.length - 1]!
    // One slice spans every surplus shape, so the gaps between them stay inside it;
    // only the last shape's gapAfter trails the slice.
    elements.push(
      passthrough(
        {
          spIndex: MAX_GROUP_DESCENDANTS,
          originalXml: slideXml.slice(first.start, last.end),
          range: [first.start, last.end],
          ...(last.gapAfter ? { gapAfter: last.gapAfter } : {}),
        },
        'unknown',
        undefined,
      ),
    )
  }

  // Background: the slide's own <p:bg> wins, otherwise inherit layout→master (read-only).
  // Inherited backgrounds resolve blip rIds against their own part's rels, not the slide's.
  const ownBackground = parseBackground(slideXml, ctx)
  // With no <p:bg> on any layer, PowerPoint paints the bg1 scheme color — visible when a
  // clrMapOvr remaps bg1 away from white (layout-clrmap-override)
  const defaultBg1 = resolveSchemeColor('bg1', ctx.theme)
  const background =
    ownBackground ??
    (ctx.layoutBg
      ? parseBackground(ctx.layoutBg, { ...ctx, mediaRels: ctx.layoutMediaRels ?? ctx.mediaRels })
      : undefined) ??
    (ctx.masterBg
      ? parseBackground(ctx.masterBg, { ...ctx, mediaRels: ctx.masterMediaRels ?? ctx.mediaRels })
      : undefined) ??
    (defaultBg1 && defaultBg1.toUpperCase() !== '#FFFFFF'
      ? { type: 'solid' as const, color: defaultBg1 }
      : undefined)
  // Only real slides carry showMasterSp (<p:sldLayout> has "sldLayout" so \b won't match)
  const masterSpHidden = /<p:sld\b[^>]*\bshowMasterSp=(?:"(?:0|false)"|'(?:0|false)')/.test(
    slideXml,
  )

  return {
    path,
    originalXml: slideXml,
    bodyPrefix: scan.bodyPrefix,
    bodySuffix: scan.bodySuffix,
    elements,
    layoutPath,
    masterPath,
    ...(background ? { background } : {}),
    ...(ownBackground || /<p:bg[\s>]/.test(slideXml) ? { bgOwn: true } : {}),
    ...(masterSpHidden ? { masterSpHidden: true } : {}),
  }
}

/** Extract the <p:bg> background fill from slide/layout/master XML (read-only). */
export function parseBackground(xml: string, ctx: ParseContext): Fill | undefined {
  // Extract only the <p:bg>…</p:bg> fragment and parse it alone, avoiding a whole-slide parse
  const m = /<p:bg\b[\s\S]*?<\/p:bg>/.exec(xml)
  if (!m) return undefined
  let doc: any
  try {
    doc = parser.parse(m[0])
  } catch {
    return undefined
  }
  const bg = doc['p:bg']
  const bgPr = bg?.['p:bgPr']
  if (bgPr) {
    // bgPr directly contains solidFill/gradFill/blipFill/pattFill
    return parseFill(bgPr, ctx)
  }
  // <p:bgRef idx>: theme fill template (1..3 → fillStyleLst, 1001..1003 → bgFillStyleLst)
  // instantiated with the referenced color as phClr; color-only fallback when unresolvable.
  const bgRef = bg?.['p:bgRef']
  if (bgRef) {
    const color = resolveColorNode(bgRef, ctx)
    const idx = parseInt(String(bgRef['@_idx'] ?? ''), 10)
    const tpl =
      idx >= 1001
        ? ctx.theme?.bgFillStyles?.[idx - 1001]
        : idx >= 1
          ? ctx.theme?.fillStyles?.[idx - 1]
          : undefined
    if (tpl) {
      const fill = parseFill(tpl, {
        ...ctx,
        phClr: color,
        mediaRels: ctx.themeMediaRels ?? ctx.mediaRels,
      })
      if (fill) return fill
    }
    if (color) return { type: 'solid', color }
  }
  return undefined
}

const NV_PR_KEYS: Record<string, string> = {
  'p:sp': 'p:nvSpPr',
  'p:pic': 'p:nvPicPr',
  'p:grpSp': 'p:nvGrpSpPr',
  'p:graphicFrame': 'p:nvGraphicFramePr',
  'p:cxnSp': 'p:nvCxnSpPr',
}

function isHiddenElement(node: any, tagName: string): boolean {
  const nvKey = NV_PR_KEYS[tagName]
  if (!nvKey) return false
  const hidden = node?.[nvKey]?.['p:cNvPr']?.['@_hidden']
  return hidden === '1' || hidden === 'true'
}

/** A paragraph-level <mc:AlternateContent> whose Choice is an a14:m equation. */
const MATH_AC_RE =
  /<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<a14:m\b[\s\S]*?<\/mc:AlternateContent>/g

/**
 * An a14:m equation a producer wrote bare, without the mc:AlternateContent
 * wrapper PowerPoint uses — WPS/Aspose exports do this, including inside table
 * cells (genoffice#2644). Matched after MATH_AC_RE, so the inner block of a
 * wrapped equation is never touched.
 */
const BARE_MATH_RE = /<a14:m\b[^>]*(?:\/>|>[\s\S]*?<\/a14:m>)/g

/**
 * Equations are paragraph children fast-xml-parser would file outside the run
 * list (losing their position and, on rebuild, the block itself). They become a
 * run carrying the block verbatim (base64 in an attribute, TextRun.rawXml after
 * parseRun), its first a:rPr (the size and colour the math is set in) and a
 * one-line reading as its display text.
 */
function mathBlockAsRun(block: string): string {
  const fallback = /<mc:Fallback\b[^>]*>([\s\S]*?)<\/mc:Fallback>/.exec(block)?.[1] ?? ''
  const fallbackText = [...fallback.matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g)]
    .map((x) => x[1]!)
    .join('')
  const math = /<a14:m\b[\s\S]*?<\/a14:m>/.exec(block)?.[0] ?? block
  const text = fallbackText || escapeXmlText(ommlToText(math))
  const rPr = /<a:rPr\b[^>]*\/>|<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/.exec(math)?.[0] ?? '<a:rPr/>'
  return `<a:r gxRaw="${utf8ToBase64(block)}">${rPr}<a:t>${text}</a:t></a:r>`
}

/**
 * The p:sp PowerPoint writes for a shape that holds an equation: the Choice
 * (a14) is the real shape, the Fallback a picture of it for older readers.
 */
export function isMathChoiceBlock(xml: string): boolean {
  return (
    /^<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<p:sp\b/.test(xml) &&
    xml.slice(0, xml.indexOf('</mc:Choice>') >>> 0).includes('<a14:m')
  )
}

export const isMemberBlock = (xml: string): boolean => isMathChoiceBlock(xml) || isObjectBlock(xml)

function utf8ToBase64(s: string): string {
  const bytes = new TextEncoder().encode(s)
  let bin = ''
  for (let i = 0; i < bytes.length; i += 0x8000)
    bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(bin)
}

function base64ToUtf8(b64: string): string {
  const bin = atob(b64)
  const bytes = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i)
  return new TextDecoder().decode(bytes)
}

function parseShapeFragment(
  sp: SpElement,
  fragXml: string,
  anchor: ByteAnchor,
  ctx: ParseContext,
): SlideElement | null {
  // <a:br/> (in-paragraph soft break) → sentinel run "\n": fast-xml-parser does not
  // preserve order, so the relative position of a:br vs a:r is lost; replacing it
  // with a line-break sentinel lets the layout layer force a break. Only affects the
  // semantic tree; the byte-fidelity side's anchor.originalXml stays the original fragment.
  // <a:fld> (slide number/date) gets the same treatment: it is structurally an a:r,
  // and rewriting the tag (attributes kept, so @_type survives for run.field) keeps
  // fields in document order instead of being appended after all plain runs.
  const semanticXml = fragXml
    .replace(MATH_AC_RE, mathBlockAsRun)
    // a bare a14:m: PowerPoint never writes it, but the equation would otherwise
    // disappear from the paragraph (and from a table cell's text) on parse
    .replace(BARE_MATH_RE, mathBlockAsRun)
    .replace(/<a:br\b[^>]*\/>|<a:br\b[\s\S]*?<\/a:br>/g, '<a:r><a:t>\n</a:t></a:r>')
    .replace(/<a:fld\b/g, '<a:r')
    .replace(/<\/a:fld>/g, '</a:r>')
  if (sp.name === 'p:grpSp' && groupExceedsBudget(fragXml)) {
    return passthrough(anchor, 'unknown', undefined)
  }
  let doc: any
  try {
    doc = parser.parse(semanticXml)
  } catch (err) {
    if (sp.name === 'p:grpSp') return passthrough(anchor, 'unknown', undefined)
    throw err
  }
  const node = doc[sp.name] ? (Array.isArray(doc[sp.name]) ? doc[sp.name][0] : doc[sp.name]) : null
  if (!node) return null

  // <p:cNvPr hidden="1">: PowerPoint never paints the shape (slideshow, PDF export,
  // or editing canvas) — consulting templates hide whole scaffold layers this way.
  // Keep the bytes (silent passthrough) so saves replay them verbatim.
  if (isHiddenElement(node, sp.name)) {
    const silent = passthrough(anchor, 'unknown', node)
    silent.noChip = true
    return silent
  }

  switch (sp.name) {
    case 'p:sp':
      // fragXml explicitly: decoration anchors carry an empty originalXml, and custGeom
      // parses from raw bytes — without it master/layout freeforms degrade to rects
      return parseSpShape(node, anchor, ctx, fragXml)
    case 'p:pic':
      // fragXml for the same reason as p:sp: pic custGeom parses from raw bytes
      return parsePicture(node, anchor, ctx, fragXml)
    case 'p:grpSp':
      return parseGroup(node, anchor, ctx, fragXml)
    case 'p:graphicFrame':
      return graphicFramePassthrough(node, anchor, ctx)
    case 'p:cxnSp':
      return parseConnector(node, anchor, ctx)
    case 'mc:AlternateContent':
      return parseAlternateContent(node, anchor, ctx, fragXml)
    default:
      return passthrough(anchor, 'unknown', node)
  }
}

function parseAlternateContent(
  node: any,
  anchor: ByteAnchor,
  ctx: ParseContext,
  fragXml: string,
): SlideElement {
  // Prefer a Choice we can render (chartEx frames live here); otherwise the Fallback
  // picture preview; otherwise keep the block byte-only (no chip, save replays it verbatim)
  const choicesRaw = node['mc:Choice']
  const choices: any[] = Array.isArray(choicesRaw) ? choicesRaw : choicesRaw ? [choicesRaw] : []
  for (const ch of choices) {
    const gfRaw = ch?.['p:graphicFrame']
    const gf = Array.isArray(gfRaw) ? gfRaw[0] : gfRaw
    if (!gf) continue
    const el = graphicFramePassthrough(gf, anchor, ctx)
    if (el && el.type !== 'passthrough') return el
  }
  if (isMathChoiceBlock(fragXml)) {
    const spRaw = choices[0]?.['p:sp']
    const el = parseSpShape(Array.isArray(spRaw) ? spRaw[0] : spRaw, anchor, ctx, fragXml)
    el.mathChoice = true
    return el
  }
  const fb = node['mc:Fallback']
  const picRaw = fb?.['p:pic']
  const pic = Array.isArray(picRaw) ? picRaw[0] : picRaw
  if (pic) {
    const el = parsePicture(pic, anchor, ctx)
    const model = choices
      .map((ch) => {
        const gf = ch?.['p:graphicFrame']
        return (Array.isArray(gf) ? gf[0] : gf)?.['a:graphic']?.['a:graphicData']?.['am3d:model3d']
      })
      .find(Boolean)
    if (model) {
      const rot = model['am3d:trans']?.['am3d:rot']
      const angle = (name: string) => Number(rot?.[`@_${name}`] ?? 0) || 0
      const target = ctx.model3dRels?.get(String(model['@_r:embed']))
      el.model3d = {
        ...(target ? { target } : {}),
        rot: { ax: angle('ax'), ay: angle('ay'), az: angle('az') },
      }
      return el
    }
    // Ink (p:contentPart) fallback bitmaps are placed by the ink's own p14:xfrm; the
    // fallback picture's box is often a much taller strip that PowerPoint never shows
    const part = choices
      .map((ch) => {
        const cp = ch?.['p:contentPart']
        return Array.isArray(cp) ? cp[0] : cp
      })
      .find((cp) => cp?.['p14:xfrm'])
    if (part) {
      el.transform = parseXfrm(part['p14:xfrm'])
      const inkml = ctx.inkParts?.get(String(part['@_r:id']))
      const ink = inkml ? parseInkml(inkml, el.transform.offset) : null
      if (ink) {
        const { x, y, cx, cy } = ink.frame
        el.ink = ink
        el.transform.offset = {
          x: x - ink.pad.x,
          y: y - ink.pad.y,
          cx: cx + ink.pad.x * 2,
          cy: cy + ink.pad.y * 2,
        }
      }
    }
    return el
  }
  const spRaw = fb?.['p:sp']
  const sp2 = Array.isArray(spRaw) ? spRaw[0] : spRaw
  if (sp2) return parseSpShape(sp2, anchor, ctx)
  const silent = passthrough(anchor, 'unknown', node)
  silent.noChip = true
  return silent
}

// ── p:sp (text box / shape) ──────────────────────────────────────────

function parseSpShape(
  node: any,
  anchor: ByteAnchor,
  ctx: ParseContext,
  rawXml?: string,
): TextElement | PassthroughElement {
  const spPr = node['p:spPr'] ?? {}
  const nv = node['p:nvSpPr']
  const ph = nv?.['p:nvPr']?.['p:ph']
  const phType = ph?.['@_type']
  const phIdx = ph?.['@_idx'] != null ? String(ph['@_idx']) : undefined
  const name = nv?.['p:cNvPr']?.['@_name']

  let transform = parseXfrm(spPr['a:xfrm'])
  // Phase 2 fix: when a placeholder omits <a:xfrm>, geometry is backfilled from layout/master inheritance.
  if (ph && lacksExt(spPr['a:xfrm'])) {
    const inherited = resolvePlaceholderTransform(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      phType,
      phIdx,
    )
    if (inherited) transform = withInheritedExt(spPr['a:xfrm'], transform, inherited)
  }

  const prstGeom = spPr['a:prstGeom']
  const presetGeometry = prstGeom?.['@_prst']
  const adjust = parseAvLst(prstGeom?.['a:avLst'])
  // custGeom needs an order-preserving command stream → parse from the raw bytes (group children get their slice via rawXml)
  const customGeometry =
    spPr['a:custGeom'] != null
      ? parseCustGeom(rawXml || anchor.originalXml, transform.offset.cx, transform.offset.cy)
      : undefined
  let fill = parseFill(spPr, ctx)
  // PowerPoint paints an explicit spPr fill over useBgFill="1" (Designer writes both; the
  // slide-background fill only applies when spPr carries no fill of its own)
  const useBgFill =
    (node['@_useBgFill'] === '1' || node['@_useBgFill'] === 'true') &&
    (fill === undefined || fill.type === 'none')
  const txBody = node['p:txBody']
  // Text style inheritance chain: placeholders inherit font size/color/font defaults from
  // layout/master; every other shape (text box or autoshape, on the slide, layout or master)
  // sits on presentation.xml defaultTextStyle — the master otherStyle is not consulted
  // (PowerPoint probe: defaultTextStyle 14pt / otherStyle 28pt → all seven shapes 14pt)
  const phChain = ph
    ? placeholderStyleChain(
        ctx.layoutPlaceholders,
        ctx.masterPlaceholders,
        ctx.masterTextStyles,
        phType,
        phIdx,
      )
    : ctx.defaultTextStyle
      ? [{ ...ctx.defaultTextStyle, src: 'presentation defaultTextStyle' }]
      : []
  // <p:style> fontRef color ranks between the shape's own lstStyle and the
  // layout/master defaults (a styled placeholder shows the style color, not the
  // master txStyles color — PowerPoint behavior, bnc904423)
  const fontRefColor = resolveColorNode(node['p:style']?.['a:fontRef'], ctx)
  const chainLayers = fontRefColor
    ? [{ levels: [{ color: fontRefColor }], src: 'shape style' }, ...phChain]
    : phChain
  const phInsets = ph
    ? resolvePlaceholderInsets(ctx.layoutPlaceholders, ctx.masterPlaceholders, phType, phIdx)
    : undefined
  const text = txBody ? parseTextBody(txBody, ctx, chainLayers, phInsets) : undefined
  // bodyPr anchor inherits along the placeholder chain (e.g. master titles anchor="ctr")
  if (ph && text && !text.anchor) {
    const inherited = resolvePlaceholderAnchor(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      phType,
      phIdx,
    )
    if (inherited) text.anchor = inherited
  }
  if (ph && text && text.anchorCtr == null) {
    const inherited = resolvePlaceholderAnchorCtr(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      phType,
      phIdx,
    )
    if (inherited != null) text.anchorCtr = inherited
  }

  let stroke = parseStroke(spPr, ctx)
  let shadow = parseShadow(spPr, ctx)
  let glow = parseGlow(spPr, ctx)
  const reflection = parseReflection(spPr)
  let scene3d = parseScene3D(spPr, ctx)
  const softEdgeRad = spPr?.['a:effectLst']?.['a:softEdge']?.['@_rad']
  // <a:fillOverlay> holds a second fill element directly (a:gradFill/…), so parseFill reads it like an spPr
  const overlayNode = spPr?.['a:effectLst']?.['a:fillOverlay']
  const fillOverlay = overlayNode ? parseFill(overlayNode, ctx) : undefined

  // <p:style> theme style reference fallback: when spPr has no explicit value, take the
  // fmtScheme template by idx (fillStyleLst/lnStyleLst/effectStyleLst) with phClr
  // substituted by the reference color; when the theme lacks the template, fall back to
  // the reference color as solid (shape styles of SmartArt pre-rendered drawings all
  // come from here). The fontRef color is filled into runs without an explicit color.
  const style = node['p:style']
  if (style && typeof style === 'object') {
    if (fill === undefined) {
      const ref = style['a:fillRef']
      const idx = parseInt(String(ref?.['@_idx'] ?? '0'), 10) || 0
      const phClr = resolveColorNode(ref, ctx)
      if (idx > 0) {
        // idx 1..3 -> fillStyleLst; 1001..1003 -> bgFillStyleLst (background style references)
        const tpl =
          idx > 1000 ? ctx.theme?.bgFillStyles?.[idx - 1001] : ctx.theme?.fillStyles?.[idx - 1]
        const tplFill = tpl
          ? parseFill(tpl, { ...ctx, phClr, mediaRels: ctx.themeMediaRels ?? ctx.mediaRels })
          : undefined
        fill = tplFill ?? (phClr ? { type: 'solid', color: phClr } : undefined)
      }
    }
    // explicit <a:ln><a:noFill/> (stroke === null) wins over the lnRef template
    if (stroke === undefined) stroke = styleRefStroke(node, ctx)
    const effectRef = style['a:effectRef']
    const effectIdx = parseInt(String(effectRef?.['@_idx'] ?? '0'), 10) || 0
    const es =
      effectIdx > 0 ? ctx.theme?.effectStyles?.[effectIdx - 1]?.['a:effectStyle'] : undefined
    if (es) {
      const tplCtx = { ...ctx, phClr: resolveColorNode(effectRef, ctx) }
      // the shape's own effect list, even an empty one, replaces the style's
      if (!shadow && !glow && spPr?.['a:effectLst'] === undefined) {
        shadow = parseShadow(es, tplCtx)
        glow = parseGlow(es, tplCtx)
      }
      // The effect style's scene and 3-D format stand in for the ones the shape does not
      // carry itself: its own a:scene3d or a:sp3d replaces the style's, each on its own
      const tpl = es as Record<string, unknown>
      if (tpl['a:scene3d'] !== undefined || tpl['a:sp3d'] !== undefined) {
        const own = (key: 'a:scene3d' | 'a:sp3d') => (spPr?.[key] !== undefined ? spPr : tpl)[key]
        scene3d = parseScene3D({ 'a:scene3d': own('a:scene3d'), 'a:sp3d': own('a:sp3d') }, tplCtx)
      }
    }
    const fontColor = resolveColorNode(style['a:fontRef'], ctx)
    if (fontColor && text) {
      for (const p of text.paragraphs) {
        for (const r of p.runs) if (!r.color) r.color = fontColor
      }
    }
  }

  // Placeholder fill inheritance: layout, then master spPr fill (blip rIds resolve in that part's rels)
  if (fill === undefined && ph) {
    const inh = resolvePlaceholderFillSpPr(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      phType,
      phIdx,
    )
    if (inh) {
      fill = parseFill(inh.spPr, {
        ...ctx,
        mediaRels:
          (inh.layer === 'layout' ? ctx.layoutMediaRels : ctx.masterMediaRels) ?? ctx.mediaRels,
      })
    }
  }

  // PowerPoint marks Insert > Text Box with txBox="1" and still writes prstGeom rect;
  // a geometry-less txBody is the legacy shape of our own inserted text boxes
  const txBox = nv?.['p:cNvSpPr']?.['@_txBox'] === '1'
  const isTextBox = txBox && !customGeometry && (!presetGeometry || presetGeometry === 'rect')
  const el: TextElement = {
    id: uid('sp'),
    type: txBody && (isTextBox || (!presetGeometry && !customGeometry)) ? 'text' : 'shape',
    anchor,
    transform,
    // <p:ph> without a type (content placeholder) defaults to body per ECMA
    placeholder: ph ? (phType ?? 'body') : undefined,
    ...(txBox ? { txBox: true } : {}),
    name,
    presetGeometry,
    ...(adjust ? { adjust } : {}),
    ...(customGeometry ? { customGeometry } : {}),
    ...(!presetGeometry && !customGeometry && !ph ? { noGeometry: true as const } : {}),
    fill,
    ...(useBgFill ? { useBgFill: true } : {}),
    ...(fillOverlay && fillOverlay.type !== 'none' ? { fillOverlay } : {}),
    ...(stroke ? { stroke } : {}),
    ...(shadow ? { shadow } : {}),
    ...(glow ? { glow } : {}),
    ...(reflection ? { reflection } : {}),
    ...(scene3d ? { scene3d } : {}),
    ...(softEdgeRad != null ? { softEdge: intOr(softEdgeRad, 0) } : {}),
    text,
  }
  return el
}

/** <p:style> lnRef -> theme lnStyleLst template stroke (phClr substituted by the reference color); falls back to a 1pt stroke in the reference color when the theme lacks the template. */
function styleRefStroke(node: any, ctx: ParseContext): Stroke | undefined {
  const ref = node?.['p:style']?.['a:lnRef']
  const idx = parseInt(String(ref?.['@_idx'] ?? '0'), 10) || 0
  if (idx <= 0) return undefined
  const phClr = resolveColorNode(ref, ctx)
  const tpl = ctx.theme?.lnStyles?.[idx - 1]
  return (
    (tpl ? parseStroke(tpl, { ...ctx, phClr }) : undefined) ??
    (phClr ? { fill: { type: 'solid', color: phClr }, width: 12700 } : undefined)
  )
}

/**
 * <a:ln> stroke: fill (solid/gradient…) + width + dash + cap + arrowheads.
 * Returns undefined when a:ln is absent (nothing specified — callers may
 * inherit from p:style/lnRef) and null for an explicit <a:noFill/> (the
 * author turned the outline off — must NOT be upgraded to a theme stroke).
 */
function parseStroke(
  spPr: any,
  ctx: ParseContext,
  fallbackColor?: string,
): Stroke | null | undefined {
  const ln = spPr?.['a:ln']
  if (!ln || typeof ln !== 'object') return undefined
  if ('a:noFill' in ln) return null
  let fill = parseFill(ln, ctx)
  // <a:ln> with no explicit fill is treated as "no stroke" (a full implementation would inherit the theme lnStyleLst);
  // connectors are the exception: with no explicit fill use the caller's fallback color (a connector without a stroke is invisible)
  if (!fill || fill.type === 'none') {
    if (!fallbackColor) return undefined
    fill = { type: 'solid', color: fallbackColor }
  }
  const capMap: Record<string, Stroke['cap']> = { flat: 'flat', rnd: 'round', sq: 'square' }
  const dash = ln['a:prstDash']?.['@_val']
  const cap = ln['@_cap'] ? capMap[ln['@_cap']] : undefined
  const cmpdMap: Record<string, Stroke['compound']> = {
    sng: 'sng',
    dbl: 'dbl',
    thickThin: 'thickThin',
    thinThick: 'thinThick',
    tri: 'tri',
  }
  const compound = ln['@_cmpd'] ? cmpdMap[ln['@_cmpd']] : undefined
  const join: Stroke['join'] =
    'a:round' in ln ? 'round' : 'a:bevel' in ln ? 'bevel' : 'a:miter' in ln ? 'miter' : undefined
  const headEnd = parseArrowEnd(ln['a:headEnd'])
  const tailEnd = parseArrowEnd(ln['a:tailEnd'])
  return {
    fill,
    width: intOr(ln['@_w'], 12700),
    ...(dash ? { dash: String(dash) } : {}),
    ...(cap ? { cap } : {}),
    ...(join ? { join } : {}),
    ...(compound && compound !== 'sng' ? { compound } : {}),
    ...(headEnd ? { headEnd } : {}),
    ...(tailEnd ? { tailEnd } : {}),
  }
}

/** Parse <a:headEnd>/<a:tailEnd> → ArrowEnd (omitted when type=none). */
function parseArrowEnd(node: any): ArrowEnd | undefined {
  if (!node || typeof node !== 'object') return undefined
  const type = String(node['@_type'] ?? 'none') as ArrowEnd['type']
  if (type === 'none') return undefined
  const wRaw = node['@_w']
  const lenRaw = node['@_len']
  const sizeMap: Record<string, ArrowEndSize> = { sm: 'sm', med: 'med', lg: 'lg' }
  return {
    type,
    ...(wRaw ? { w: sizeMap[wRaw] ?? 'med' } : {}),
    ...(lenRaw ? { len: sizeMap[lenRaw] ?? 'med' } : {}),
  }
}

// ── p:cxnSp (connector) ─────────────────────────────────────────────

/**
 * Connectors: line / straightConnector / bentConnector / curvedConnector.
 * Semantically = a stroke-only shape (geometry name + adjust + stroke/arrows);
 * the start/end connections (a:stCxn/endCxn) only affect editor snapping, and
 * rendering just draws by xfrm + flip.
 */
function parseConnector(node: any, anchor: ByteAnchor, ctx: ParseContext): TextElement {
  const spPr = node['p:spPr'] ?? {}
  const nvCxn = node['p:nvCxnSpPr']
  const name = nvCxn?.['p:cNvPr']?.['@_name']
  const prstGeom = spPr['a:prstGeom']
  // Stroke priority: explicit <a:ln> (when it has no fill, complete the color from the lnRef reference color/dk1, keeping arrows and dashes)
  // -> lnRef theme template -> dk1 solid-line fallback (a connector without a stroke is effectively invisible)
  const refStroke = styleRefStroke(node, ctx)
  const fallback =
    (refStroke?.fill.type === 'solid' ? refStroke.fill.color : undefined) ??
    ctx.theme?.colors?.['dk1'] ??
    '#000000'
  const explicitStroke = parseStroke(spPr, ctx, spPr?.['a:ln'] ? fallback : undefined)
  // null = author explicitly disabled the outline; only an *absent* a:ln
  // falls back (so an unstyled connector never turns invisible)
  const stroke =
    explicitStroke === null
      ? undefined
      : (explicitStroke ??
        refStroke ??
        ({ fill: { type: 'solid', color: fallback }, width: 12700 } satisfies Stroke))
  // Attachment <a:stCxn>/<a:endCxn>: target shape cNvPr id + connection point index (for move-following)
  const cxnPr = nvCxn?.['p:cNvCxnSpPr']
  const st = cxnPr?.['a:stCxn']
  const end = cxnPr?.['a:endCxn']
  const cxnRef = (n: any) =>
    n?.['@_id'] != null ? { id: parseInt(n['@_id'], 10), idx: intOr(n['@_idx'], 0) } : undefined
  const connection =
    st || end
      ? {
          ...(cxnRef(st) ? { start: cxnRef(st)! } : {}),
          ...(cxnRef(end) ? { end: cxnRef(end)! } : {}),
        }
      : undefined
  return {
    id: uid('cxn'),
    type: 'shape',
    anchor,
    transform: parseXfrm(spPr['a:xfrm']),
    name,
    presetGeometry: prstGeom?.['@_prst'] ?? 'line',
    ...(parseAvLst(prstGeom?.['a:avLst']) ? { adjust: parseAvLst(prstGeom?.['a:avLst']) } : {}),
    ...(connection ? { connection } : {}),
    fill: { type: 'none' },
    ...(stroke ? { stroke } : {}),
  }
}

/** <a:effectLst><a:outerShdw> outer shadow. */
function parseGlow(spPr: any, ctx: ParseContext): import('./types').GlowEffect | undefined {
  const glow = spPr?.['a:effectLst']?.['a:glow']
  if (!glow || typeof glow !== 'object') return undefined
  const color = resolveColorNode(glow, ctx)
  if (!color) return undefined
  const rad = glow['@_rad'] != null ? parseInt(glow['@_rad'], 10) : 0
  return { color, radius: Number.isFinite(rad) ? rad : 0 }
}

/** <a:effectLst><a:reflection> element-level reflection (flipped fading copy). */
function parseReflection(spPr: any): import('./types').ReflectionEffect | undefined {
  const r = spPr?.['a:effectLst']?.['a:reflection']
  if (!r || typeof r !== 'object') return undefined
  return {
    blurRad: intOr(r['@_blurRad'], 0),
    startA: r['@_stA'] != null ? intOr(r['@_stA'], 100000) / 100000 : 1,
    endPos: r['@_endPos'] != null ? intOr(r['@_endPos'], 100000) / 100000 : 1,
    dist: intOr(r['@_dist'], 0),
    ...(r['@_endA'] != null ? { endA: intOr(r['@_endA'], 0) / 100000 } : {}),
  }
}

function parseShadow(spPr: any, ctx: ParseContext): ShadowEffect | undefined {
  const outer = spPr?.['a:effectLst']?.['a:outerShdw']
  const shdw = outer ?? spPr?.['a:effectLst']?.['a:innerShdw']
  if (!shdw || typeof shdw !== 'object') return undefined
  const color = resolveColorNode(shdw, ctx)
  if (!color) return undefined
  const sx = shdw['@_sx'] != null ? intOr(shdw['@_sx'], 100000) / 100000 : undefined
  const sy = shdw['@_sy'] != null ? intOr(shdw['@_sy'], 100000) / 100000 : undefined
  const kx = shdw['@_kx'] != null ? intOr(shdw['@_kx'], 0) / 60000 : undefined
  const ky = shdw['@_ky'] != null ? intOr(shdw['@_ky'], 0) / 60000 : undefined
  return {
    color,
    blurRad: intOr(shdw['@_blurRad'], 0),
    dist: intOr(shdw['@_dist'], 0),
    dirDeg: intOr(shdw['@_dir'], 0) / 60000,
    ...(outer ? {} : { inner: true }),
    ...(sx != null ? { sx } : {}),
    ...(sy != null ? { sy } : {}),
    ...(kx ? { kxDeg: kx } : {}),
    ...(ky ? { kyDeg: ky } : {}),
    ...(typeof shdw['@_algn'] === 'string' ? { algn: shdw['@_algn'] } : {}),
  }
}

/** <a:scene3d> (camera + light rig) and <a:sp3d> (extrusion). Only attached when a camera exists. */
function parseScene3D(spPr: any, ctx: ParseContext): import('./types').Scene3D | undefined {
  const s3 = spPr?.['a:scene3d']
  const camera = s3?.['a:camera']
  const cameraPreset = camera?.['@_prst']
  if (!cameraPreset) return undefined
  const sp3d = spPr?.['a:sp3d']
  const rot = (node: any): { lat: number; lon: number; rev: number } | undefined => {
    const r = node?.['a:rot']
    if (!r || typeof r !== 'object') return undefined
    return { lat: intOr(r['@_lat'], 0), lon: intOr(r['@_lon'], 0), rev: intOr(r['@_rev'], 0) }
  }
  const rig = s3['a:lightRig']
  const bevelT = sp3d?.['a:bevelT']
  const bevelB = sp3d?.['a:bevelB']
  const bevel = (node: any) => ({
    wEmu: intOr(node?.['@_w'], 76200),
    hEmu: intOr(node?.['@_h'], 76200),
    preset: typeof node?.['@_prst'] === 'string' ? node['@_prst'] : 'circle',
  })
  const extrusionClr = sp3d?.['a:extrusionClr']
  const extrusionColor =
    extrusionClr && typeof extrusionClr === 'object'
      ? resolveColorNode(extrusionClr, ctx)
      : undefined
  const cameraRot = rot(camera)
  const lightRot = rot(rig)
  const contourW = intOr(sp3d?.['@_contourW'], 0)
  const contourClr = sp3d?.['a:contourClr']
  const contourColor =
    contourClr && typeof contourClr === 'object' ? resolveColorNode(contourClr, ctx) : undefined
  return {
    cameraPreset,
    ...(cameraRot ? { cameraRot } : {}),
    ...(camera['@_fov'] != null ? { cameraFov: intOr(camera['@_fov'], 0) } : {}),
    ...(rig?.['@_rig'] ? { lightRig: rig['@_rig'] } : {}),
    ...(rig?.['@_dir'] ? { lightDir: rig['@_dir'] } : {}),
    ...(lightRot ? { lightRot } : {}),
    ...(sp3d?.['@_extrusionH'] != null ? { extrusionEmu: intOr(sp3d['@_extrusionH'], 0) } : {}),
    ...(sp3d?.['@_z'] != null ? { zEmu: intOr(sp3d['@_z'], 0) } : {}),
    ...(extrusionColor ? { extrusionColor } : {}),
    ...(sp3d?.['@_prstMaterial'] ? { material: sp3d['@_prstMaterial'] } : {}),
    ...(bevelT !== undefined ? { bevelTop: bevel(bevelT) } : {}),
    ...(bevelB !== undefined ? { bevelBottom: bevel(bevelB) } : {}),
    // a width with no colour named is drawn in black, as PowerPoint draws it; a colour with
    // no width draws nothing and is kept, so the width can be given later
    ...(contourW > 0 || contourColor
      ? { contour: { wEmu: contourW, color: contourColor ?? '#000000' } }
      : {}),
  }
}

/** <a:avLst> adjust values: <a:gd name="adj" fmla="val 50000"/> → { adj: 50000 }. */
function parseAvLst(avLst: any): Record<string, number> | undefined {
  const gdRaw = avLst?.['a:gd']
  if (!gdRaw) return undefined
  const list = Array.isArray(gdRaw) ? gdRaw : [gdRaw]
  const out: Record<string, number> = {}
  for (const gd of list) {
    const name = gd?.['@_name']
    const m = /^val\s+(-?\d+)/.exec(String(gd?.['@_fmla'] ?? ''))
    if (name && m) out[name] = parseInt(m[1]!, 10)
  }
  return Object.keys(out).length ? out : undefined
}

// ── p:grpSp (group) ────────────────────────────────────────

const GROUP_CHILD_TAGS = ['p:sp', 'p:pic', 'p:grpSp', 'p:graphicFrame', 'p:cxnSp'] as const
const MAX_GROUP_DEPTH = 64
const MAX_GROUP_DESCENDANTS = 10_000

interface GroupParseBudget {
  remaining: number
}

/**
 * Whether a group's child coordinate system is usable: the scale it implies
 * (group ext / chExt, per axis) must keep the group box inside the coordinate
 * range the write path emits into — COORD_MAX, the ST_PositiveCoordinate ceiling
 * generate.ts clamps every a:ext to, with non-finite values refused outright.
 * The group box is measured after one more trip through the same scale, which is
 * what bounds the nested-group case; every group PowerPoint writes sits orders of
 * magnitude below the bound.
 *
 * Each axis is judged on its own, and a zero on one axis is not a verdict about
 * the other: PowerPoint writes ext cy=0 / chExt cy=0 for a horizontal connector
 * group, and a zero chExt (or ext) is a legitimate degenerate group, not a
 * malformed one. Every consumer already maps a zero axis to scale 1
 * (pptx-ops: `ch?.cx ? … : 1`, pptx-render: `ch?.cx || …`) — the very mapping
 * the 1:1 fallback gives — so scale 1 costs nothing and the chOff coordinate
 * that positions the child survives. Only a real quotient can overflow, and
 * non-finite input is refused outright on either side of the mapping.
 */
function groupScaleWithinWriteRange(groupExt: EmuRect, childExt: EmuRect): boolean {
  // An attribute outside the int64 the schema allows parses to Infinity
  // (parseInt of a 400-digit string). Infinity/NaN on any field that feeds the
  // mapping — the group origin, the group box, chOff, chExt — would carry
  // straight into the layout tree, so the child coordinate system goes.
  const mapped = [
    groupExt.x,
    groupExt.y,
    groupExt.cx,
    groupExt.cy,
    childExt.x,
    childExt.y,
    childExt.cx,
    childExt.cy,
  ]
  if (!mapped.every(Number.isFinite)) return false
  const axes: Array<[number, number]> = [
    [groupExt.cx, childExt.cx],
    [groupExt.cy, childExt.cy],
  ]
  for (const [g, ch] of axes) {
    // ch <= 0 (0 for a degenerate group, negative only in a broken file) is
    // scale 1 on this axis: no quotient, nothing to overflow, and the sibling
    // axis is never consulted here. Scale 1 leaves the group box at |g|, which
    // is the a:ext the write path already clamps on its own.
    if (ch <= 0) continue
    if (g * (g / ch) > COORD_MAX) return false
  }
  return true
}

function groupExceedsBudget(xml: string): boolean {
  const tags = new Set<string>(GROUP_CHILD_TAGS)
  GROUP_TAG_RE.lastIndex = 0
  let groupDepth = 0
  let descendants = 0
  let match: RegExpExecArray | null
  while ((match = GROUP_TAG_RE.exec(xml))) {
    const tag = match[0]
    if (tag.startsWith('<!--') || tag.startsWith('<![') || tag.startsWith('<?')) continue
    const closing = tag.startsWith('</')
    const self = !closing && tag.endsWith('/>')
    const name = GROUP_NAME_RE.exec(tag)?.[1] ?? ''
    if (closing) {
      if (name === 'p:grpSp') groupDepth--
      continue
    }
    if (name === 'p:grpSp') {
      if (groupDepth > 0 && ++descendants > MAX_GROUP_DESCENDANTS) return true
      if (!self && ++groupDepth > MAX_GROUP_DEPTH) return true
      continue
    }
    if (groupDepth > 0 && tags.has(name) && ++descendants > MAX_GROUP_DESCENDANTS) return true
  }
  return false
}

function parseGroup(
  node: any,
  anchor: ByteAnchor,
  ctx: ParseContext,
  rawXml?: string,
  depth = 0,
  budget: GroupParseBudget = { remaining: MAX_GROUP_DESCENDANTS },
): GroupElement {
  const grpSpPr = node['p:grpSpPr'] ?? {}
  const xfrm = grpSpPr['a:xfrm']
  const transform = parseXfrm(xfrm)
  const name = node['p:nvGrpSpPr']?.['p:cNvPr']?.['@_name']
  // grpSpPr fill: children with <a:grpFill/> inherit it (a nested grpFill defers to the outer group)
  const groupFill =
    'a:grpFill' in grpSpPr ? ctx.groupFill : (parseFill(grpSpPr, ctx) ?? ctx.groupFill)
  const childCtx = groupFill === ctx.groupFill ? ctx : { ...ctx, groupFill }

  // Child coordinate system: <a:chOff>/<a:chExt> (child coords are based on it, mapped to the parent when rendering)
  const chOff = xfrm?.['a:chOff']
  const chExt = xfrm?.['a:chExt']
  let childOffset: EmuRect | undefined =
    chOff || chExt
      ? {
          x: chOff ? parseInt(chOff['@_x'], 10) || 0 : 0,
          y: chOff ? parseInt(chOff['@_y'], 10) || 0 : 0,
          cx: chExt ? parseInt(chExt['@_cx'], 10) || 0 : 0,
          cy: chExt ? parseInt(chExt['@_cy'], 10) || 0 : 0,
        }
      : undefined
  // ext/chExt was unbounded, so the scale multiplied straight into the layout tree:
  // ext=2^31 with chExt=1 carries an ordinary 1e6 EMU child ~2e11 px away. Bound it by
  // the write path's own range (COORD_MAX) and drop the child coordinate system when it
  // is not representable there, leaving the 1:1 mapping every consumer already handles.
  if (childOffset && !groupScaleWithinWriteRange(transform.offset, childOffset)) {
    childOffset = undefined
  }

  const group: GroupElement = {
    id: uid('grp'),
    type: 'group',
    anchor,
    transform,
    name,
    children: [],
    ...(childOffset ? { childOffset } : {}),
  }
  if (depth >= MAX_GROUP_DEPTH || budget.remaining <= 0) return group

  // Recursively parse children. Child byte anchors are group-local (only for
  // render/editor positioning; saving still uses the whole group's originalXml:
  // if any child is dirty the whole group regenerates).
  const groupXml = rawXml || anchor.originalXml
  const slices = sliceGroupChildren(groupXml)
  const byTag: Record<string, GroupChildSlice[]> = {}
  for (const s of slices) (byTag[s.name] ??= []).push(s)
  const ordered: Array<{ el: SlideElement; start: number }> = []
  for (const tag of GROUP_CHILD_TAGS) {
    const raw = node[tag]
    if (!raw) continue
    const list = Array.isArray(raw) ? raw : [raw]
    list.forEach((child, i) => {
      if (budget.remaining <= 0) return
      budget.remaining--
      const slice = byTag[tag]?.[i]
      const el = parseGroupChild(tag, child, childCtx, slice?.xml, depth + 1, budget)
      if (el) ordered.push({ el, start: slice?.start ?? Number.MAX_SAFE_INTEGER })
    })
    if (budget.remaining <= 0) break
  }
  // ink, an extended chart or a 3D model is read as the same block is at the top level
  const blocks = node['mc:AlternateContent']
  const blockList: any[] = Array.isArray(blocks) ? blocks : blocks ? [blocks] : []
  blockList.forEach((block, i) => {
    const slice = byTag['mc:AlternateContent']?.[i]
    if (!slice || !isMemberBlock(slice.xml) || budget.remaining <= 0) return
    budget.remaining--
    let el: SlideElement | null
    if (isMathChoiceBlock(slice.xml)) {
      const choice = Array.isArray(block['mc:Choice']) ? block['mc:Choice'][0] : block['mc:Choice']
      const sp = Array.isArray(choice?.['p:sp']) ? choice['p:sp'][0] : choice?.['p:sp']
      el = sp ? parseGroupChild('p:sp', sp, childCtx, slice.xml, depth + 1, budget) : null
      if (el) el.mathChoice = true
    } else {
      el = parseAlternateContent(
        block,
        { spIndex: -1, originalXml: '', range: [0, 0] },
        childCtx,
        slice.xml,
      )
      const nvId = /<p:cNvPr\b[^>]*\bid="([^"]+)"/.exec(slice.xml)?.[1]
      if (nvId != null) el.nvId = nvId
      // a block that cannot be drawn still stands where its frame says
      if (el.type === 'passthrough' && el.noChip) el.transform = firstFrame(slice.xml)
    }
    if (el) ordered.push({ el, start: slice.start })
  })
  // fast-xml-parser batches same-name children; the slice offsets restore document order (z-order)
  ordered.sort((a, b) => a.start - b.start)
  group.children = ordered.map((o) => o.el)
  return group
}

/** Parse a group child (uses the child node's own bytes as originalXml, only for regeneration positioning). */
function parseGroupChild(
  tag: string,
  child: any,
  ctx: ParseContext,
  rawXml?: string,
  depth = 0,
  budget: GroupParseBudget = { remaining: MAX_GROUP_DESCENDANTS },
): SlideElement | null {
  // Child byte anchor: no independent byte roundtrip inside a group (whole group passes through), so use an empty anchor.
  const childAnchor: ByteAnchor = { spIndex: -1, originalXml: '', range: [0, 0] }
  if (isHiddenElement(child, tag)) return null
  let el: SlideElement | null
  switch (tag) {
    case 'p:sp':
      el = parseSpShape(child, childAnchor, ctx, rawXml)
      break
    case 'p:pic':
      el = parsePicture(child, childAnchor, ctx, rawXml)
      break
    case 'p:grpSp':
      el = parseGroup(child, childAnchor, ctx, rawXml, depth, budget)
      break
    case 'p:graphicFrame':
      el = graphicFramePassthrough(child, childAnchor, ctx)
      break
    case 'p:cxnSp':
      el = parseConnector(child, childAnchor, ctx)
      break
    default:
      return null
  }
  const nvId = groupChildNvId(child)
  if (el && nvId != null) el.nvId = nvId
  return el
}

/** Child's <p:cNvPr id> (the nv*Pr container name varies by tag, so try each). */
function groupChildNvId(child: any): string | undefined {
  for (const key of ['p:nvSpPr', 'p:nvPicPr', 'p:nvGrpSpPr', 'p:nvGraphicFramePr', 'p:nvCxnSpPr']) {
    const id = child?.[key]?.['p:cNvPr']?.['@_id']
    if (id != null) return String(id)
  }
  return undefined
}

// Same tag matching style as scan.ts (tolerates '>' inside attribute values);
// the comment alternative comes first so a comment body containing '<' is skipped whole
const GROUP_TAG_RE = /<!--[\s\S]*?-->|<\/?(?:[^<>"']|"[^"]*"|'[^']*')*>/g
const GROUP_NAME_RE = /^<\/?\s*([A-Za-z_][\w:.-]*)/

interface GroupChildSlice {
  name: string
  xml: string
  start: number
}

/**
 * Group source XML → source fragments of direct child shapes, in document order.
 * Per-tag index order matches fast-xml-parser's same-name arrays; `start` restores
 * cross-tag document order. custGeom also needs source-order command parsing.
 */
function sliceGroupChildren(xml: string): GroupChildSlice[] {
  const out: GroupChildSlice[] = []
  const tags = new Set<string>([...GROUP_CHILD_TAGS, 'mc:AlternateContent'])
  GROUP_TAG_RE.lastIndex = 0
  let depth = 0
  let start = -1
  let startName = ''
  let m: RegExpExecArray | null
  while ((m = GROUP_TAG_RE.exec(xml))) {
    const tag = m[0]
    if (tag.startsWith('<!--') || tag.startsWith('<![') || tag.startsWith('<?')) continue
    const closing = tag.startsWith('</')
    const self = !closing && tag.endsWith('/>')
    const name = GROUP_NAME_RE.exec(tag)?.[1] ?? ''
    if (closing) {
      depth--
      if (depth === 1 && startName) {
        out.push({ name: startName, xml: xml.slice(start, m.index + tag.length), start })
        startName = ''
      }
    } else if (self) {
      // Self-closing direct children also need a slot, keeping indices aligned with the parsed arrays
      if (depth === 1 && tags.has(name)) out.push({ name, xml: tag, start: m.index })
    } else {
      // depth 0 = the group's own open tag; depth 1 = direct children
      if (depth === 1 && tags.has(name)) {
        start = m.index
        startName = name
      }
      depth++
    }
  }
  return out
}

/** Direct child fragments of a p:grpSp in document order (depth-aware: nested groups stay one slice). */
export function sliceGroupChildXmls(grpXml: string): string[] {
  return sliceGroupChildren(grpXml)
    .filter((s) => s.name !== 'mc:AlternateContent' || isMemberBlock(s.xml))
    .map((s) => s.xml)
}

/** The markup-compatibility blocks directly in a p:grpSp that are no member this model holds. */
export function unheldGroupBlocks(grpXml: string): string[] {
  return sliceGroupChildren(grpXml)
    .filter((s) => s.name === 'mc:AlternateContent' && !isMemberBlock(s.xml))
    .map((s) => s.xml)
}

function firstFrame(xml: string): Transform {
  const m =
    /<(?:a|p|p14):xfrm\b[^>]*>\s*<a:off x="(-?\d+)" y="(-?\d+)"\/>\s*<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(
      xml,
    )
  const n = (i: number) => Number(m?.[i] ?? 0)
  return { offset: { x: n(1), y: n(2), cx: n(3), cy: n(4) }, rot: 0, flipH: false, flipV: false }
}

// ── p:pic (picture) ──────────────────────────────────────────────────

/** r:embed of an <a:blip>, falling back to the Office 2016 <asvg:svgBlip> extension.
    SVG-only pictures (e.g. PowerPoint 365 vector logos) can carry a bare <a:blip>
    whose only image reference is the svgBlip inside a:extLst — without this
    fallback such pictures resolve to no media and render as a broken-image box. */
function blipEmbedId(blip: any): string | undefined {
  return blip?.['@_r:embed'] || svgBlipEmbedId(blip)
}

/** r:embed of the Office 2016 <asvg:svgBlip> extension (the vector PowerPoint actually draws). */
function svgBlipEmbedId(blip: any): string | undefined {
  const exts = blip?.['a:extLst']?.['a:ext']
  for (const ext of Array.isArray(exts) ? exts : exts ? [exts] : []) {
    for (const [key, value] of Object.entries(ext as Record<string, any>)) {
      if (key === 'svgBlip' || key.endsWith(':svgBlip')) {
        const id = value?.['@_r:embed']
        if (id) return id
      }
    }
  }
  return undefined
}

/** Media part behind a blip: the svgBlip vector when present (PowerPoint 2016+ draws it and
    keeps r:embed only as a legacy raster fallback — a prod deck's fallback PNG is a blank
    white square), else the r:embed raster. */
function blipMediaRef(blip: any, embedId: string | undefined, ctx: ParseContext): string {
  const svgId = svgBlipEmbedId(blip)
  return (svgId && ctx.mediaRels?.get(svgId)) || (embedId && ctx.mediaRels?.get(embedId)) || ''
}

function parsePicture(
  node: any,
  anchor: ByteAnchor,
  ctx: ParseContext,
  rawXml?: string,
): PictureElement {
  const spPr = node['p:spPr'] ?? {}
  let transform = parseXfrm(spPr['a:xfrm'])
  // Pictures dropped into a placeholder may omit <a:xfrm> entirely; geometry comes from layout/master
  const picPh = node['p:nvPicPr']?.['p:nvPr']?.['p:ph']
  if (picPh && lacksExt(spPr['a:xfrm'])) {
    const inherited = resolvePlaceholderTransform(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      picPh['@_type'],
      picPh['@_idx'] != null ? String(picPh['@_idx']) : undefined,
    )
    if (inherited) transform = withInheritedExt(spPr['a:xfrm'], transform, inherited)
  }
  const blipFill = node['p:blipFill']
  const blip = blipFill?.['a:blip']
  const embedId = blipEmbedId(blip)
  const mediaRef = blipMediaRef(blip, embedId, ctx)
  const name = node['p:nvPicPr']?.['p:cNvPr']?.['@_name']
  const descr = node['p:nvPicPr']?.['p:cNvPr']?.['@_descr']
  const srcRect = parseSrcRect(blipFill?.['a:srcRect'])
  // picture styles outline geometry (ellipse avatars/rounded-corner frames etc.); rect is the default and not recorded
  let picGeom = spPr['a:prstGeom']?.['@_prst']
  let picAdjust = parseAvLst(spPr['a:prstGeom']?.['a:avLst'])
  // Placeholder pictures without their own geometry clip to the layout/master
  // placeholder's shape (e.g. a parallelogram picture placeholder)
  if (!picGeom && !spPr['a:custGeom'] && picPh) {
    const inheritedGeom = resolvePlaceholderPresetGeom(
      ctx.layoutPlaceholders,
      ctx.masterPlaceholders,
      picPh['@_type'],
      picPh['@_idx'] != null ? String(picPh['@_idx']) : undefined,
    )
    if (inheritedGeom) {
      picGeom = inheritedGeom.prst
      picAdjust = parseAvLst(inheritedGeom.avLstRaw)
    }
  }
  // custGeom picture frame (photo clipped to a freeform path, e.g. diagonal hero images)
  const customGeometry =
    spPr['a:custGeom'] != null
      ? parseCustGeom(rawXml || anchor.originalXml, transform.offset.cx, transform.offset.cy)
      : undefined
  const scene3d = parseScene3D(spPr, ctx)
  const softEdgeRad = spPr['a:effectLst']?.['a:softEdge']?.['@_rad']
  const alphaAmt = blip?.['a:alphaModFix']?.['@_amt']
  const opacity =
    alphaAmt != null ? Math.max(0, Math.min(1, parseInt(alphaAmt, 10) / 100000)) : undefined
  const stroke = parseStroke(spPr, ctx)
  const shadow = parseShadow(spPr, ctx)
  const glow = parseGlow(spPr, ctx)
  const reflection = parseReflection(spPr)
  // "Withheld from the model" on a picture, video or audio shape. spPr is the one
  // legal extension slot here: p:nvPicPr admits only cNvPr + cNvPicPr, and
  // cNvPr takes attributes alone, which the user's own alt text already uses.
  const redact = readRedactLabel(spPr)
  // Pic's own spPr fill: PowerPoint draws it as a backdrop behind the (possibly translucent) blip
  const fill = parseFill(spPr, ctx)
  const duotone = parseDuotone(blip, ctx)
  const clrChange = parseClrChange(blip, ctx)
  const lum = parseLum(blip)
  const biLevel = parseBiLevel(blip)
  const rawPic = rawXml || anchor.originalXml
  const imgEffects = readImageEffects(rawPic)
  const layerId = originalPictureRid(rawPic) ?? imgPropsLayerId(blip)
  const layerRef = (layerId && ctx.mediaRels?.get(layerId)) || undefined
  const layerBurnt = !layerRef && /<a14:imgLayer\b/.test(rawPic)
  // Audio/video: a:videoFile/a:audioFile under p:nvPr; blipFill is the poster frame.
  // p14-only media (extLst p14:media r:embed, no legacy tag) resolves the same way.
  const nvPr = node['p:nvPicPr']?.['p:nvPr']
  const avNode = nvPr?.['a:videoFile'] ?? nvPr?.['a:audioFile']
  let media: PictureElement['media']
  if (avNode !== undefined) {
    const kind = nvPr?.['a:videoFile'] !== undefined ? ('video' as const) : ('audio' as const)
    const link = avNode?.['@_r:link']
    const rel = link ? ctx.avRels?.get(String(link)) : undefined
    media = {
      kind,
      ...(rel ? { target: rel.target, ...(rel.external ? { external: true } : {}) } : {}),
    }
  } else {
    const extRaw = nvPr?.['p:extLst']?.['p:ext']
    const exts = Array.isArray(extRaw) ? extRaw : extRaw ? [extRaw] : []
    const embed = exts.map((e: any) => e?.['p14:media']?.['@_r:embed']).find((v: any) => v != null)
    const rel = embed != null ? ctx.avRels?.get(String(embed)) : undefined
    if (rel) {
      const kind = /\.(mp3|wav|m4a|aac|ogg|flac|wma)$/i.test(rel.target) ? 'audio' : 'video'
      media = { kind, target: rel.target, ...(rel.external ? { external: true } : {}) }
    }
  }
  return {
    id: uid('pic'),
    type: 'picture',
    anchor,
    transform,
    name,
    ...(descr ? { descr } : {}),
    ...(redact ? { redact } : {}),
    mediaRef,
    ...(srcRect ? { srcRect } : {}),
    ...(blipFill && typeof blipFill === 'object' && 'a:tile' in blipFill ? { tile: true } : {}),
    ...(picGeom && picGeom !== 'rect'
      ? { presetGeometry: picGeom, ...(picAdjust ? { adjust: picAdjust } : {}) }
      : {}),
    ...(customGeometry ? { customGeometry } : {}),
    ...(scene3d ? { scene3d } : {}),
    ...(opacity != null && opacity < 1 ? { opacity } : {}),
    ...(softEdgeRad != null ? { softEdge: intOr(softEdgeRad, 0) } : {}),
    ...(media ? { media } : {}),
    ...(fill ? { fill } : {}),
    ...(duotone ? { duotone } : {}),
    ...(clrChange ? { clrChange } : {}),
    ...(lum ? { lum } : {}),
    ...(biLevel != null ? { biLevel } : {}),
    ...(imgEffects ? { imgEffects } : {}),
    ...(layerRef ? { layerRef } : {}),
    ...(layerBurnt ? { layerBurnt: true as const } : {}),
    ...(stroke ? { stroke } : {}),
    ...(shadow ? { shadow } : {}),
    ...(glow ? { glow } : {}),
    ...(reflection ? { reflection } : {}),
  }
}

/** <a:srcRect l/t/r/b> (1/1000 %) → 0..1 fractions; all zero → undefined. */
function parseSrcRect(sr: any): PictureElement['srcRect'] | undefined {
  if (!sr || typeof sr !== 'object') return undefined
  const f = (k: string) => intOr(sr[`@_${k}`], 0) / 100000
  const rect = { l: f('l'), t: f('t'), r: f('r'), b: f('b') }
  if (!rect.l && !rect.t && !rect.r && !rect.b) return undefined
  return rect
}

// ── p:graphicFrame (table / chart / smartart / ole) kind detection ───

/**
 * chartUserShapes overlays, straight lines only (cdr:relSizeAnchor from/to are
 * fractions of the chart frame). Other overlay shapes are rare and skipped.
 */
function parseChartUserLines(
  usXml: string,
  ctx: ParseContext,
): NonNullable<import('./chart').ChartModel['userLines']> {
  let doc: any
  try {
    doc = parser.parse(usXml)
  } catch {
    return []
  }
  const anchorsRaw = doc['c:userShapes']?.['cdr:relSizeAnchor']
  const anchors: any[] = Array.isArray(anchorsRaw) ? anchorsRaw : anchorsRaw ? [anchorsRaw] : []
  const out: NonNullable<import('./chart').ChartModel['userLines']> = []
  for (const a of anchors) {
    const spRaw = a?.['cdr:sp']
    const sp = Array.isArray(spRaw) ? spRaw[0] : spRaw
    const spPr = sp?.['cdr:spPr']
    const prst = spPr?.['a:prstGeom']?.['@_prst']
    if (prst !== 'line' && prst !== 'straightConnector1') continue
    const color = resolveColorNode(spPr?.['a:ln']?.['a:solidFill'], ctx)
    if (!color) continue
    const frac = (n: any) => {
      const v = parseFloat(String(n ?? ''))
      return Number.isFinite(v) ? v : 0
    }
    const w = parseInt(spPr?.['a:ln']?.['@_w'], 10)
    out.push({
      x1: frac(a?.['cdr:from']?.['cdr:x']),
      y1: frac(a?.['cdr:from']?.['cdr:y']),
      x2: frac(a?.['cdr:to']?.['cdr:x']),
      y2: frac(a?.['cdr:to']?.['cdr:y']),
      color,
      widthEmu: Number.isFinite(w) && w > 0 ? w : 9525,
    })
  }
  return out
}

/**
 * chartUserShapes text boxes / shapes (cdr:sp with a body, anything but the straight lines
 * handled above): anchored by frame fractions (relSizeAnchor) or EMU from+ext (absSizeAnchor),
 * mapped into slide coordinates and parsed as ordinary shapes. Read-only overlays.
 */
function parseChartUserShapes(
  usXml: string,
  frame: Transform,
  anchor: ByteAnchor,
  ctx: ParseContext,
): TextElement[] {
  let doc: any
  try {
    doc = parser.parse(usXml)
  } catch {
    return []
  }
  const root = doc['c:userShapes']
  if (!root || !frame.offset.cx || !frame.offset.cy) return []
  const list = (k: string): any[] => {
    const raw = root[k]
    return Array.isArray(raw) ? raw : raw ? [raw] : []
  }
  const num = (n: any) => {
    const v = parseFloat(String(n ?? ''))
    return Number.isFinite(v) ? v : 0
  }
  const out: TextElement[] = []
  const build = (a: any, rect: { x: number; y: number; cx: number; cy: number }) => {
    const spRaw = a?.['cdr:sp']
    const sps: any[] = Array.isArray(spRaw) ? spRaw : spRaw ? [spRaw] : []
    for (const sp of sps) {
      const spPr = sp?.['cdr:spPr'] ?? {}
      const prst = spPr['a:prstGeom']?.['@_prst']
      if (prst === 'line' || prst === 'straightConnector1') continue
      if (rect.cx <= 0 || rect.cy <= 0) continue
      const xfrm = spPr['a:xfrm'] ?? {}
      const nv = sp?.['cdr:nvSpPr'] ?? {}
      const pNode = {
        'p:nvSpPr': {
          'p:cNvPr': nv['cdr:cNvPr'] ?? {},
          'p:cNvSpPr': nv['cdr:cNvSpPr'] ?? {},
          'p:nvPr': {},
        },
        'p:spPr': {
          ...spPr,
          'a:xfrm': {
            ...(xfrm['@_rot'] ? { '@_rot': xfrm['@_rot'] } : {}),
            ...(xfrm['@_flipH'] ? { '@_flipH': xfrm['@_flipH'] } : {}),
            ...(xfrm['@_flipV'] ? { '@_flipV': xfrm['@_flipV'] } : {}),
            'a:off': { '@_x': String(Math.round(rect.x)), '@_y': String(Math.round(rect.y)) },
            'a:ext': { '@_cx': String(Math.round(rect.cx)), '@_cy': String(Math.round(rect.cy)) },
          },
        },
        ...(sp?.['cdr:style'] ? { 'p:style': sp['cdr:style'] } : {}),
        ...(sp?.['cdr:txBody'] ? { 'p:txBody': sp['cdr:txBody'] } : {}),
      }
      const el = parseSpShape(pNode, anchor, ctx)
      if (el.type === 'text' || el.type === 'shape') out.push(el as TextElement)
    }
  }
  for (const a of list('cdr:relSizeAnchor')) {
    const fx = num(a?.['cdr:from']?.['cdr:x'])
    const fy = num(a?.['cdr:from']?.['cdr:y'])
    const tx = num(a?.['cdr:to']?.['cdr:x'])
    const ty = num(a?.['cdr:to']?.['cdr:y'])
    build(a, {
      x: frame.offset.x + fx * frame.offset.cx,
      y: frame.offset.y + fy * frame.offset.cy,
      cx: (tx - fx) * frame.offset.cx,
      cy: (ty - fy) * frame.offset.cy,
    })
  }
  for (const a of list('cdr:absSizeAnchor')) {
    const fx = num(a?.['cdr:from']?.['cdr:x'])
    const fy = num(a?.['cdr:from']?.['cdr:y'])
    build(a, {
      x: frame.offset.x + fx * frame.offset.cx,
      y: frame.offset.y + fy * frame.offset.cy,
      cx: num(a?.['cdr:ext']?.['@_cx']),
      cy: num(a?.['cdr:ext']?.['@_cy']),
    })
  }
  return out
}

function graphicFramePassthrough(node: any, anchor: ByteAnchor, ctx: ParseContext): SlideElement {
  const data = node['a:graphic']?.['a:graphicData']
  const uri: string = data?.['@_uri'] ?? ''
  // Table: semantic parsing (read-only render; save still uses the anchor's original bytes)
  if (uri.includes('/table') && data?.['a:tbl']) {
    const table = parseTable(node, data['a:tbl'], anchor, ctx)
    if (table) return table
  }
  // chartEx (cx namespace, e.g. funnel/sunburst): same read-only semantics as classic charts
  if (uri.includes('/chartex')) {
    const rid = data?.['cx:chart']?.['@_r:id']
    const chartXml = rid ? ctx.chartXmls?.get(String(rid)) : undefined
    const ovXml = rid ? ctx.chartThemeOverrides?.get(String(rid)) : undefined
    const chartTheme = ovXml ? themeWithOverride(ctx.theme, ovXml) : ctx.theme
    const model = chartXml ? parseChartExXml(chartXml, chartTheme) : null
    if (model) {
      const cNvPr = node['p:nvGraphicFramePr']?.['p:cNvPr']
      return {
        id: uid('chart'),
        type: 'chart',
        anchor,
        transform: parseXfrm(node['p:xfrm']),
        name: cNvPr?.['@_name'],
        ...(cNvPr?.['@_descr'] ? { descr: cNvPr['@_descr'] } : {}),
        chart: model,
      } satisfies ChartElement
    }
  }
  // Chart: read the referenced chart part for semantic parsing (read-only render; save uses original bytes)
  if (uri.includes('/chart')) {
    const rid = data?.['c:chart']?.['@_r:id']
    const chartXml = rid ? ctx.chartXmls?.get(rid) : undefined
    const ovXml = rid ? ctx.chartThemeOverrides?.get(String(rid)) : undefined
    const chartTheme = ovXml ? themeWithOverride(ctx.theme, ovXml) : ctx.theme
    // Fill resolver bound to the chart part's own rels (blip rIds live there, not on
    // the slide) and to the chart-local theme (accents may be remapped per chart)
    const chartFillCtx: ParseContext = {
      ...ctx,
      mediaRels: ctx.chartMediaRels?.get(String(rid)),
      theme: chartTheme,
    }
    const model = chartXml
      ? parseChartXml(chartXml, chartTheme, (spPr) => parseFill(spPr, chartFillCtx))
      : null
    if (model && ctx.chartStyleRels?.has(String(rid))) model.hasStylePart = true
    let userShapes: TextElement[] = []
    const frameXfrm = parseXfrm(node['p:xfrm'])
    if (model) {
      const usXml = rid ? ctx.chartUserShapes?.get(String(rid)) : undefined
      if (usXml) {
        const lines = parseChartUserLines(usXml, ctx)
        if (lines.length) model.userLines = lines
        userShapes = parseChartUserShapes(usXml, frameXfrm, anchor, ctx)
      }
    }
    if (model) {
      const cNvPr = node['p:nvGraphicFramePr']?.['p:cNvPr']
      const descr: string | undefined = cNvPr?.['@_descr'] || undefined
      // any other deck's stock chart keeps the marks it has been drawn with
      if (model.stock && descr === 'aislides-chart') model.stock.appWritten = true
      return {
        id: uid('chart'),
        type: 'chart',
        anchor,
        transform: frameXfrm,
        name: cNvPr?.['@_name'],
        ...(descr ? { descr } : {}),
        chart: model,
        ...(userShapes.length ? { userShapes } : {}),
      } satisfies ChartElement
    }
  }
  let kind: PassthroughElement['kind'] = 'unknown'
  if (uri.includes('/table')) kind = 'table'
  else if (uri.includes('/chart')) kind = 'chart'
  else if (uri.includes('/diagram') || uri.includes('SmartArt')) kind = 'smartart'
  else if (uri.includes('/ole')) kind = 'ole'
  const transform = parseXfrm(node['p:xfrm'])
  const el: PassthroughElement = {
    id: uid('gf'),
    type: 'passthrough',
    anchor,
    transform,
    kind,
  }
  // SmartArt read-only preview: dgm:relIds@r:dm → prerendered drawing part (assembled in index.ts)
  if (kind === 'smartart') {
    const dm = data?.['dgm:relIds']?.['@_r:dm']
    // A layout of this app's own is laid out here from the data part, at the frame's
    // size: the cached drawing is what other readers show, and may be older than both
    const loRel = data?.['dgm:relIds']?.['@_r:lo']
    const ownLayout = ownDgmLayout(loRel ? ctx.diagramLayouts?.get(String(loRel)) : undefined)
    const ownData = ownLayout && dm ? ctx.diagramDatas?.get(String(dm)) : undefined
    if (ownLayout && ownData && transform) {
      const { cx, cy } = transform.offset
      const ownColors = data?.['dgm:relIds']?.['@_r:cs']
      const version = ownDgmLayoutVersion(ctx.diagramLayouts?.get(String(loRel)) ?? '')
      const { drawing: drawn, ...said } = layDiagramOut(ownLayout, ownData, cx, cy, {
        version,
        colorsXml: ownColors ? ctx.diagramColors?.get(String(ownColors)) : undefined,
        face: ctx.theme?.minorFont,
        quickStyleXml: ctx.diagramQuickStyles?.get(String(data?.['dgm:relIds']?.['@_r:qs'] ?? '')),
        resolveColor: (xml) => resolveDiagramColor(xml, ctx),
      })
      el.diagram = {
        layout: ownLayout,
        version,
        items: readDgmItems(ownData),
        drawn,
        ...said,
      }
      // the drawing is laid out from the data part, whose relationships name its pictures
      const ownRels = ctx.diagramDataMediaRels?.get(String(dm))
      const shapes = ownDiagramShapes(drawn, ownRels ? { ...ctx, mediaRels: ownRels } : ctx)
      if (shapes.length) el.previewShapes = shapes
    }
    const csRel = data?.['dgm:relIds']?.['@_r:cs']
    const dataXml = dm ? ctx.diagramDatas?.get(String(dm)) : undefined
    const colorsXml = csRel ? ctx.diagramColors?.get(String(csRel)) : undefined
    const cachedXml = dm ? ctx.diagramDrawings?.get(String(dm)) : undefined
    const foreign =
      !ownLayout && dataXml && transform
        ? readForeignDiagram({
            layoutXml: loRel ? ctx.diagramLayouts?.get(String(loRel)) : undefined,
            dataXml,
            drawingXml: cachedXml,
            colorsXml,
            quickStyleXml: ctx.diagramQuickStyles?.get(
              String(data?.['dgm:relIds']?.['@_r:qs'] ?? ''),
            ),
            cx: transform.offset.cx,
            cy: transform.offset.cy,
            face: ctx.theme?.minorFont,
          })
        : undefined
    if (foreign && !foreign.cached) {
      // the file's drawing is this app's own for these parts: laid out like one of its diagrams
      const shapes = ownDiagramShapes(foreign.drawn, ctx)
      if (shapes.length) {
        el.diagram = foreign
        el.previewShapes = shapes
      }
    }
    if (cachedXml && !el.previewShapes) {
      const shapes = cachedDiagramShapes(
        cachedXml,
        dataXml,
        colorsXml,
        ctx,
        dm ? ctx.diagramMediaRels?.get(String(dm)) : undefined,
        loRel ? ctx.diagramLayouts?.get(String(loRel)) : undefined,
      )
      if (shapes.length) el.previewShapes = shapes
    }
    if (foreign?.cached && (foreign.layout || el.previewShapes)) el.diagram = foreign
    if (!el.previewShapes?.length && transform) {
      // No prerendered drawing — or an empty one (unfinished writers): lay the
      // node tree out ourselves, dispatched on the layout part's uniqueId
      const dataXml = dm ? ctx.diagramDatas?.get(String(dm)) : undefined
      if (dataXml) {
        const lo = data?.['dgm:relIds']?.['@_r:lo']
        const cs = data?.['dgm:relIds']?.['@_r:cs']
        const layoutXml = lo ? ctx.diagramLayouts?.get(String(lo)) : undefined
        const partId = dgmPartId(layoutXml)
        const uniqueId = partId ? dgmBaseId(partId).split('/').pop() : undefined
        const colorsXml = cs ? ctx.diagramColors?.get(String(cs)) : undefined
        const shapes = layoutDiagramFallback(
          dataXml,
          ctx,
          transform.offset.cx,
          transform.offset.cy,
          uniqueId,
          colorsXml,
          layoutXml,
        )
        if (shapes.length) el.previewShapes = shapes
      }
    }
  }
  // OLE read-only preview: p:pic embedded in graphicData (often inside mc:AlternateContent/mc:Fallback),
  // or — in legacy converted decks — a VML shape keyed by the oleObj spid (v:imagedata, usually WMF/EMF)
  if (kind === 'ole') {
    // A substitute pic without a blip (Aspose writes an empty one) must not
    // short-circuit the VML spid preview path
    const pic = findDescendantPic(data)
    const hasBlip = pic?.['p:blipFill']?.['a:blip']?.['@_r:embed'] != null
    if (pic && hasBlip) el.previewPicture = parsePicture(pic, anchor, ctx)
    else if (transform) {
      const oleObj =
        data?.['p:oleObj'] ??
        data?.['mc:AlternateContent']?.['mc:Choice']?.['p:oleObj'] ??
        data?.['mc:AlternateContent']?.['mc:Fallback']?.['p:oleObj']
      const spid = oleObj?.['@_spid']
      const mediaRef = spid != null ? ctx.vmlPreviews?.get(String(spid)) : undefined
      if (mediaRef) {
        el.previewPicture = { id: uid('olepic'), type: 'picture', anchor, transform, mediaRef }
      }
    }
  }
  return el
}

/**
 * The shapes of a diagram's cached drawing as another application wrote it; none when the
 * drawing is a stub. `drawingRels` are the picture relationships of the drawing part itself.
 */
export function cachedDiagramShapes(
  drawingXml: string,
  dataXml: string | undefined,
  colorsXml: string | undefined,
  ctx: ParseContext,
  drawingRels: Map<string, string> | undefined,
  layoutXml?: string,
): SlideElement[] {
  // PowerPoint re-renders SmartArt from data+colors, so the drawing part's cached
  // text color can be stale — resolve the truth per modelId from the color part
  const txColors = diagramTextColors(dataXml, colorsXml, ctx, layoutXml)
  const shapes = parseDiagramDrawing(
    drawingXml,
    drawingRels ? { ...ctx, mediaRels: drawingRels } : ctx,
    txColors,
  )
  // A single text-less shape is a stub (writers emit just a background rect);
  // the caller falls through to the layout fallback instead of drawing one giant block
  const meaningful =
    shapes.length > 1 ||
    shapes.some((sh: any) =>
      sh.text?.paragraphs?.some((par: any) => par.runs?.some((r: any) => r.text?.trim())),
    )
  return shapes.length && meaningful ? shapes : []
}

/**
 * SmartArt prerendered drawing part (diagrams/drawingN.xml, dsp namespace) →
 * read-only shapes. dsp:sp/dsp:spPr/dsp:txBody/dsp:style are structurally
 * isomorphic to the p: prefix, so after a prefix swap the p:sp parser is reused
 * directly (shape colors fall back to dsp:style's fillRef/lnRef/fontRef theme
 * references). Coordinate system: the diagram canvas (origin 0,0, size ≈
 * graphicFrame ext).
 */
/**
 * dsp text-color truth: map dsp modelId → diagram-colors styleLbl txFillClrLst color,
 * via the data part's presentation points (presStyleLbl). PowerPoint resolves SmartArt
 * text from these, ignoring the drawing part's cached (possibly stale) fontRef color.
 */
function diagramTextColors(
  dataXml: string | undefined,
  colorsXml: string | undefined,
  ctx: ParseContext,
  layoutXml?: string,
): Map<string, string> {
  const out = new Map<string, string>()
  if (!dataXml || !colorsXml) return out
  const lblColor = new Map<string, string>()
  for (const m of colorsXml.matchAll(/<dgm:styleLbl name="([^"]+)">([\s\S]*?)<\/dgm:styleLbl>/g)) {
    const lst = /<dgm:txFillClrLst[^>]*>([\s\S]*?)<\/dgm:txFillClrLst>/.exec(m[2]!)?.[1]
    if (!lst) continue
    const cm = /<a:schemeClr val="([^"]+)"|<a:srgbClr val="([^"]+)"/.exec(lst)
    if (!cm) continue
    const c = cm[1]
      ? resolveColorNode({ 'a:schemeClr': { '@_val': cm[1] } }, ctx)
      : '#' + String(cm[2]).toUpperCase()
    if (c) lblColor.set(m[1]!, c)
  }
  if (!lblColor.size) return out
  const textNodes = textLayoutNodes(layoutXml)
  const pres = [
    ...dataXml.matchAll(/<dgm:pt modelId="([^"]+)" type="pres"[\s\S]*?<\/dgm:pt>/g),
  ].map((m) => ({
    id: m[1]!,
    of: /presAssocID="([^"]+)"/.exec(m[0])?.[1],
    name: /presName="([^"]+)"/.exec(m[0])?.[1],
    color: lblColor.get(/presStyleLbl="([^"]+)"/.exec(m[0])?.[1] ?? ''),
  }))
  for (const p of pres) {
    // PowerPoint caches a text-only node's text on the shape under it (Basic Pyramid's
    // levelTx on level) and draws it in the text node's colours
    const own = textNodes.has(p.name ?? '')
    const texts =
      own || !textNodes.size
        ? []
        : pres.filter((t) => t.of === p.of && textNodes.has(t.name ?? '') && t.color)
    const c =
      texts.length && texts.every((t) => t.color === texts[0]!.color) ? texts[0]!.color : p.color
    if (c) out.set(p.id, c)
  }
  return out
}

/** Names of the layout nodes that lay text out (`<dgm:alg type="tx">`) */
function textLayoutNodes(layoutXml: string | undefined): Set<string> {
  const out = new Set<string>()
  for (const m of layoutXml?.matchAll(/<dgm:layoutNode\b[^>]*\bname="([^"]+)"[^>]*>/g) ?? []) {
    const rest = layoutXml!.slice(m.index! + m[0].length)
    const end = rest.search(/<dgm:layoutNode\b|<\/dgm:layoutNode>/)
    if (/<dgm:alg type="tx"/.test(end < 0 ? rest : rest.slice(0, end))) out.add(m[1]!)
  }
  return out
}

/** A colour element of a diagram's colours part as the slide's theme resolves it */
export function resolveDiagramColor(colorXml: string, ctx: ParseContext): string | undefined {
  const node = parser.parse(`<x>${colorXml}</x>`)?.x
  return node ? resolveColorNode(node, ctx) : undefined
}

/** The shapes of a drawing this app wrote for one of its own layouts; `ctx` needs the theme alone */
export const ownDiagramShapes = (drawingXml: string, ctx: ParseContext): SlideElement[] =>
  parseDiagramDrawing(drawingXml, ctx)

function parseDiagramDrawing(
  drawingXml: string,
  parentCtx: ParseContext,
  txColors?: Map<string, string>,
): SlideElement[] {
  // SmartArt text inherits from the diagram's own text styles (theme minor font), not the
  // presentation defaultTextStyle: POI customGeo has defaultTextStyle latin=Arial and
  // PowerPoint still draws the diagram in Calibri
  const csFont = resolveFontRef('+mn-cs', parentCtx.theme)
  const ctx: ParseContext = {
    ...parentCtx,
    defaultTextStyle: csFont
      ? { levels: Array.from({ length: 9 }, () => ({ csFont, csFontRef: '+mn-cs' })) }
      : undefined,
  }
  // Hard returns inside one a:t are paragraph breaks in SmartArt (PowerPoint regenerates
  // the text from the data model; prod deck: three sentences → three bullets). Marked
  // before parsing so they stay apart from the <a:br/> soft-break sentinel.
  const xml = drawingXml
    .replace(/<(\/?)dsp:/g, '<$1p:')
    .replace(
      /<a:t(\s[^>]*)?>([^<]*\n[^<]*)<\/a:t>/g,
      (_m, attrs: string | undefined, t: string) =>
        `<a:t${attrs ?? ''}>${t.replace(/\r?\n/g, DGM_PARA_BREAK)}</a:t>`,
    )
  let doc: any
  try {
    doc = parser.parse(xml)
  } catch {
    return []
  }
  const spTree = doc['p:drawing']?.['p:spTree']
  if (!spTree) return []
  const spsRaw = spTree['p:sp']
  const sps: any[] = Array.isArray(spsRaw) ? spsRaw : spsRaw ? [spsRaw] : []
  // custGeom (connector lines of org charts / radial layouts) parses from the raw slice
  const rawSps = xml.match(/<p:sp[\s>][\s\S]*?<\/p:sp>/g) ?? []
  const rawOf = (i: number): string | undefined =>
    rawSps.length === sps.length ? rawSps[i] : undefined
  const out: SlideElement[] = []
  const keep = (el: SlideElement, sp: any): void => {
    if (el.type === 'passthrough') return
    const modelId = sp['@_modelId']
    if (modelId != null && modelId !== '') el.modelId = String(modelId)
    out.push(el)
  }
  for (const [i, spNode] of sps.entries()) {
    let sp = spNode
    // The preview layer has no byte fidelity (never written back); the anchor is a placeholder
    const anchor: ByteAnchor = { spIndex: -1, originalXml: '', range: [0, 0] }
    // Text color truth comes from the color part (see diagramTextColors); explicit run
    // colors in the txBody still win since the fontRef is only the inherited fallback
    const txC = txColors?.get(String(sp['@_modelId'] ?? ''))
    if (txC && sp['p:txBody']) {
      sp = {
        ...sp,
        'p:style': {
          ...(sp['p:style'] ?? {}),
          'a:fontRef': { '@_idx': 'minor', 'a:srgbClr': { '@_val': txC.replace('#', '') } },
        },
      }
    }
    // dsp:txXfrm gives the text its own frame; split text off the shape so both
    // render with their proper transforms (text rotation is shape rot + txXfrm rot)
    const txXfrm = sp['p:txXfrm']
    const txBody = sp['p:txBody']
    if (txXfrm && typeof txXfrm === 'object' && txBody) {
      const shapeOnly = { ...sp }
      delete shapeOnly['p:txBody']
      keep(parseSpShape(shapeOnly, anchor, ctx, rawOf(i)), sp)
      const spRot = parseInt(sp['p:spPr']?.['a:xfrm']?.['@_rot'] ?? '0', 10) || 0
      const txRot = parseInt(txXfrm['@_rot'] ?? '0', 10) || 0
      const textXfrm = { ...txXfrm, '@_rot': String(spRot + txRot) }
      // Keep fontRef for the text color only. Copying the whole p:style still
      // applies effectRef, so the split text frame would redraw the shape's shadow/glow.
      const fontRef = sp['p:style']?.['a:fontRef']
      const textSp = {
        'p:nvSpPr': sp['p:nvSpPr'],
        'p:spPr': {
          'a:xfrm': textXfrm,
          'a:prstGeom': { '@_prst': 'rect' },
          'a:noFill': {},
          'a:ln': { 'a:noFill': {} },
        },
        ...(fontRef ? { 'p:style': { 'a:fontRef': fontRef } } : {}),
        'p:txBody': txBody,
      }
      keep(parseSpShape(textSp, anchor, ctx), sp)
      continue
    }
    keep(parseSpShape(sp, anchor, ctx, rawOf(i)), sp)
  }
  for (const el of out) if ('text' in el && el.text) splitDiagramParagraphs(el.text)
  return out
}

const DGM_PARA_BREAK = '\u2029'

function splitDiagramParagraphs(body: TextBody): void {
  if (!body.paragraphs.some((p) => p.runs.some((r) => r.text.includes(DGM_PARA_BREAK)))) return
  const out: Paragraph[] = []
  for (const p of body.paragraphs) {
    let cur: Paragraph = { ...p, runs: [] }
    for (const r of p.runs) {
      r.text.split(DGM_PARA_BREAK).forEach((part, i) => {
        if (i > 0) {
          out.push(cur)
          cur = { ...p, runs: [] }
        }
        if (part) cur.runs.push({ ...r, text: part })
      })
    }
    out.push(cur)
  }
  body.paragraphs = out
}

/** Find the first p:pic in the graphicData subtree (piercing wrappers like mc:AlternateContent). */
/**
 * SmartArt fallback layout when the pptx carries no prerendered drawing part
 * (Aspose-generated decks): only flat node lists under the doc root are laid out,
 * as the basic-block-list snake (child h = 0.6w, gap ≈ 0.115w, last row centered,
 * blocks max-fit to the frame, grid anchored top-left; measured against PowerPoint).
 * Hierarchies (org charts etc.) still fall back to the chip.
 */
/** One dgm data node: own text paragraphs, optional explicit dgm:spPr, children in srcOrd order. */
interface DgmTreeNode {
  id: string
  texts: string[]
  spPr?: any
  children: DgmTreeNode[]
  /** dgm:pt type="asst": org-chart assistant (own row, hangs left of the trunk) */
  asst?: boolean
  /** Explicit ST_HierBranchStyle from the presentation point ('hang'/'l'/'r'/'std'; init omitted) */
  hierBranch?: string
  /** Explicit run size (pt) authored on the node text; autofit otherwise */
  sizePt?: number
  /** presStyleLbl / presStyleIdx of the node's own shape (PowerPoint's recorded color slot) */
  styleLbl?: string
  styleIdx?: number
}

const MAX_DGM_TREE_DEPTH = 256

/** Depth-first bullet lines of a node's descendants (lvl 1 = direct child). */
function dgmBulletLines(node: DgmTreeNode, lvl = 1): Array<{ text: string; lvl: number }> {
  const out: Array<{ text: string; lvl: number }> = []
  for (const c of node.children) {
    for (const t of c.texts.length ? c.texts : ['']) if (t) out.push({ text: t, lvl })
    out.push(...dgmBulletLines(c, lvl + 1))
  }
  return out
}

/** colorsN.xml styleLbl → fillClrLst colors (modifiers applied), resolved against the theme. */
function diagramLabelFills(
  colorsXml: string | undefined,
  ctx: ParseContext,
): Map<string, string[]> {
  const out = new Map<string, string[]>()
  if (!colorsXml) return out
  let doc: any
  try {
    doc = parser.parse(colorsXml)
  } catch {
    return out
  }
  const raw = doc?.['dgm:colorsDef']?.['dgm:styleLbl']
  const lbls: any[] = Array.isArray(raw) ? raw : raw ? [raw] : []
  for (const lbl of lbls) {
    const lst = lbl?.['dgm:fillClrLst']
    if (!lst || typeof lst !== 'object') continue
    const fills: string[] = []
    for (const tag of COLOR_NODE_TAGS) {
      const v = lst[tag]
      for (const c of Array.isArray(v) ? v : v ? [v] : []) {
        const hex = resolveColorNode({ [tag]: c }, ctx)
        if (hex) fills.push(hex.slice(0, 7))
      }
    }
    if (fills.length) out.set(String(lbl['@_name']), fills)
  }
  return out
}

/** Synthetic sp node for the diagram fallback: box in EMU, solid fill, optional text lines. */
function dgmSp(
  box: { x: number; y: number; cx: number; cy: number },
  fill: string | { spPr: any },
  lines: Array<{ text: string; lvl: number; sizePt: number; bold?: boolean }>,
  opts: {
    prst?: string
    textColor?: string
    align?: 'l' | 'ctr'
    anchor?: 't' | 'ctr'
    stroke?: string
    noFill?: boolean
    adj?: number
    /** Named adjust values (multi-adj presets like downArrow adj1/adj2) */
    adjs?: Array<{ name: string; val: number }>
    /** xfrm rotation (60000ths of a degree) */
    rot?: number
  } = {},
): any {
  const fillNode = opts.noFill
    ? { 'a:noFill': {} }
    : typeof fill === 'string'
      ? { 'a:solidFill': { 'a:srgbClr': { '@_val': fill.replace('#', '') } } }
      : { 'a:solidFill': fill.spPr?.['a:solidFill'] }
  return {
    'p:spPr': {
      'a:xfrm': {
        ...(opts.rot ? { '@_rot': String(opts.rot) } : {}),
        'a:off': { '@_x': String(Math.round(box.x)), '@_y': String(Math.round(box.y)) },
        'a:ext': { '@_cx': String(Math.round(box.cx)), '@_cy': String(Math.round(box.cy)) },
      },
      'a:prstGeom': {
        '@_prst': opts.prst ?? 'rect',
        ...(opts.adjs?.length
          ? {
              'a:avLst': {
                'a:gd': opts.adjs.map((a) => ({
                  '@_name': a.name,
                  '@_fmla': 'val ' + Math.round(a.val),
                })),
              },
            }
          : opts.adj != null
            ? {
                'a:avLst': { 'a:gd': { '@_name': 'adj', '@_fmla': 'val ' + Math.round(opts.adj) } },
              }
            : {}),
      },
      ...fillNode,
      ...(opts.stroke
        ? {
            'a:ln': {
              '@_w': '9525',
              'a:solidFill': { 'a:srgbClr': { '@_val': opts.stroke.replace('#', '') } },
            },
          }
        : {}),
    },
    ...(lines.length
      ? {
          'p:txBody': {
            'a:bodyPr': { '@_anchor': opts.anchor ?? 'ctr' },
            'a:p': lines.map((l) => ({
              'a:pPr': {
                '@_algn': opts.align ?? 'ctr',
                ...(l.lvl > 0
                  ? {
                      '@_marL': String(228600 * l.lvl),
                      '@_indent': '-114300',
                      'a:buChar': { '@_char': '\u2022' },
                    }
                  : { 'a:buNone': {} }),
              },
              'a:r': {
                'a:rPr': {
                  '@_sz': String(Math.round(l.sizePt * 100)),
                  ...(l.bold ? { '@_b': '1' } : {}),
                  'a:solidFill': {
                    'a:srgbClr': { '@_val': (opts.textColor ?? '#FFFFFF').replace('#', '') },
                  },
                },
                'a:t': l.text,
              },
            })),
          },
        }
      : {}),
  }
}

/** Tint toward white keeping pct of the color (fallback body panels). */
function dgmTint(hex: string, pct: number): string {
  const h = hex.replace('#', '')
  const mix = (i: number) =>
    Math.round(255 * (1 - pct) + parseInt(h.slice(i, i + 2), 16) * pct)
      .toString(16)
      .toUpperCase()
      .padStart(2, '0')
  return '#' + mix(0) + mix(2) + mix(4)
}

/**
 * SmartArt without a usable prerendered drawing: lay the data tree out ourselves.
 * Flat lists keep the PowerPoint-measured tile grid; hierarchical data dispatches on
 * the layout part's uniqueId to a small family of hand-written algorithms
 * (columns / table list / stacked list / hierarchy), defaulting to top-node tiles
 * with descendant bullet text.
 */
export function layoutDiagramFallback(
  dataXml: string,
  ctx: ParseContext,
  frameCx: number,
  frameCy: number,
  layoutId?: string,
  colorsXml?: string,
  layoutXml?: string,
): SlideElement[] {
  let doc: any
  try {
    doc = parser.parse(dataXml)
  } catch {
    return []
  }
  const model = doc['dgm:dataModel']
  const ptsRaw = model?.['dgm:ptLst']?.['dgm:pt']
  const pts: any[] = Array.isArray(ptsRaw) ? ptsRaw : ptsRaw ? [ptsRaw] : []
  const cxnsRaw = model?.['dgm:cxnLst']?.['dgm:cxn']
  const cxns: any[] = Array.isArray(cxnsRaw) ? cxnsRaw : cxnsRaw ? [cxnsRaw] : []
  const docId = pts.find((p) => p?.['@_type'] === 'doc')?.['@_modelId']
  if (docId == null) return []
  // dgm:pt type defaults to 'node'; some writers emit it explicitly
  const nodePts = new Map(
    pts
      .filter((p) => p?.['@_type'] == null || p?.['@_type'] === 'node' || p?.['@_type'] === 'asst')
      .map((p) => [String(p['@_modelId']), p]),
  )
  // Plain parent-child connections (type absent or parOf), grouped by parent, ordered by srcOrd
  // Node → explicit hierBranch (on its presentation point, via presOf): 'hang'/'l'/'r'
  // force a hanging branch, 'std' forces side-by-side, 'init' leaves it to the heuristic
  const presPts = new Map(
    pts.filter((p) => p?.['@_type'] === 'pres').map((p) => [String(p['@_modelId']), p]),
  )
  const hierBranchOf = new Map<string, string>()
  // Node → recorded color slot of its own shape (first node* labelled presentation point)
  const styleOf = new Map<string, { lbl: string; idx: number }>()
  for (const pres of presPts.values()) {
    const prSet = pres?.['dgm:prSet']
    // Standard is the element without a value
    const branch = prSet?.['dgm:presLayoutVars']?.['dgm:hierBranch']
    const hb = branch == null ? undefined : (branch['@_val'] ?? 'std')
    const assoc = prSet?.['@_presAssocID']
    if (hb && assoc && !hierBranchOf.has(String(assoc))) hierBranchOf.set(String(assoc), String(hb))
    const lbl = prSet?.['@_presStyleLbl']
    if (assoc && lbl && /^node\d/.test(String(lbl)) && !styleOf.has(String(assoc)))
      styleOf.set(String(assoc), {
        lbl: String(lbl),
        idx: parseInt(prSet['@_presStyleIdx'], 10) || 0,
      })
  }
  const bySrc = new Map<string, any[]>()
  for (const c of cxns) {
    const t = c?.['@_type']
    if (t != null && t !== 'parOf') continue
    if (!nodePts.has(String(c['@_destId']))) continue
    const k = String(c['@_srcId'])
    if (!bySrc.has(k)) bySrc.set(k, [])
    bySrc.get(k)!.push(c)
  }
  for (const arr of bySrc.values())
    arr.sort((a, b) => (parseInt(a['@_srcOrd'], 10) || 0) - (parseInt(b['@_srcOrd'], 10) || 0))
  const seen = new Set<string>()
  const build = (id: string, depth = 0): DgmTreeNode[] =>
    (bySrc.get(id) ?? [])
      .map((c) => String(c['@_destId']))
      .filter((d) => !seen.has(d) && (seen.add(d), true))
      .map((d) => {
        const pt = nodePts.get(d)
        const sizePt = collectDgmRunSize(pt)
        const style = styleOf.get(d)
        return {
          id: d,
          texts: collectDgmTexts(pt),
          ...(sizePt ? { sizePt } : {}),
          ...(style ? { styleLbl: style.lbl, styleIdx: style.idx } : {}),
          ...(pt?.['dgm:spPr']?.['a:solidFill'] ? { spPr: pt['dgm:spPr'] } : {}),
          ...(pt?.['@_type'] === 'asst' ? { asst: true } : {}),
          ...(hierBranchOf.has(d) && hierBranchOf.get(d) !== 'init'
            ? { hierBranch: hierBranchOf.get(d) }
            : {}),
          children: depth < MAX_DGM_TREE_DEPTH ? build(d, depth + 1) : [],
        }
      })
  const roots = build(String(docId))
  if (!roots.length) return []

  const labelFills = diagramLabelFills(colorsXml, ctx)
  // node1 fillClrLst cycle (accent scheme colors) for nodes without a recorded slot
  const colors = labelFills.get('node1') ??
    labelFills.get('node0') ?? [
      resolveColorNode({ 'a:schemeClr': { '@_val': 'accent1' } }, ctx) ?? '#4472C4',
    ]
  const colorOf = (node: DgmTreeNode, i: number): string | { spPr: any } => {
    if (node.spPr) return { spPr: node.spPr }
    const slot = node.styleLbl ? labelFills.get(node.styleLbl) : undefined
    return slot ? slot[(node.styleIdx ?? 0) % slot.length]! : colors[i % colors.length]!
  }
  const hasHierarchy = roots.some((r) => r.children.length)
  const sps: any[] = []
  // Text sizes scale with the box and shrink with line count (SmartArt autofit, coarse)
  const fitSize = (boxCyEmu: number, nLines: number, cap = 26) => {
    const boxPt = boxCyEmu / 12700
    return Math.max(8, Math.min(cap, (boxPt * 0.82) / Math.max(nLines, 1) / 1.35))
  }
  // Width-aware variant: also shrink until the longest word fits the box width and
  // the wrapped line count fits the height (coarse 0.62em average char advance)
  const fitSizeW = (boxCyEmu: number, boxCxEmu: number, texts: string[], cap = 26) => {
    let s = fitSize(boxCyEmu, Math.max(texts.length, 1), cap)
    const boxWPt = (boxCxEmu / 12700) * 0.92
    const boxHPt = (boxCyEmu / 12700) * 0.9
    const longest = Math.max(0, ...texts.flatMap((t) => t.split(/\s+/).map((w) => w.length)))
    if (longest) s = Math.min(s, boxWPt / (longest * 0.62))
    for (let i = 0; i < 3; i++) {
      const lines = texts.reduce(
        (acc, t) => acc + Math.max(1, Math.ceil((t.length * 0.62 * s) / boxWPt)),
        0,
      )
      const need = lines * 1.35 * s
      if (need <= boxHPt) break
      s *= Math.sqrt(boxHPt / need)
    }
    return Math.max(6, s)
  }
  const byLayout =
    layoutId === 'cycle4'
      ? 'cycleMatrix'
      : layoutId != null && /^arrow5/.test(layoutId)
        ? 'arrowRing'
        : layoutId != null && /^hProcess3(#|$)/.test(layoutId)
          ? 'ruleArrow'
          : layoutId === 'hList1' || layoutId === 'hList2'
            ? 'columns'
            : layoutId === 'hList3'
              ? 'tableList'
              : layoutId != null && /^pList/.test(layoutId)
                ? 'pictureList'
                : layoutId != null && /^list/.test(layoutId)
                  ? 'boxList'
                  : layoutId === 'vList5' || (layoutId != null && /^Bracket/.test(layoutId))
                    ? 'sideList'
                    : layoutId === 'vProcess5'
                      ? 'stepped'
                      : layoutId != null && /^(vList|vProcess)/.test(layoutId)
                        ? 'stacked'
                        : layoutId != null && /^bList/.test(layoutId)
                          ? 'cards'
                          : layoutId != null && /^process4(#|$)/.test(layoutId)
                            ? 'arrowBands'
                            : layoutId != null && /^(process|hProcess|bProcess)/.test(layoutId)
                              ? 'procCards'
                              : layoutId != null && /^lProcess/.test(layoutId)
                                ? 'colProcess'
                                : layoutId != null && /^equation/.test(layoutId)
                                  ? 'equation'
                                  : layoutId != null && /^pyramid/.test(layoutId)
                                    ? 'pyramid'
                                    : layoutId != null && /^Picture/.test(layoutId)
                                      ? 'strips'
                                      : layoutId === 'chevron2'
                                        ? 'chevronList'
                                        : layoutId != null && /^chevron/.test(layoutId)
                                          ? 'chevronRow'
                                          : layoutId != null &&
                                              /^(cycle[127]|radial)/.test(layoutId)
                                            ? 'cycle'
                                            : layoutId != null && /orgchart/i.test(layoutId)
                                              ? 'orgChart'
                                              : layoutId != null && /^hierarchy/.test(layoutId)
                                                ? 'hierarchy'
                                                : 'blocks'
  const family = byLayout === 'blocks' && !hasHierarchy ? 'flatGrid' : byLayout

  if (family === 'flatGrid') {
    // Flat list: tile grid (PowerPoint-measured GAP/aspect)
    const n = roots.length
    const GAP = 0.115
    const ASPECT = 0.6
    const availCy = frameCy * 0.98
    let cols = 1
    let best = 0
    for (let c = 1; c <= n; c++) {
      const r = Math.ceil(n / c)
      const w = Math.min(frameCx / (c + (c - 1) * GAP), availCy / (r * ASPECT + (r - 1) * GAP))
      if (w > best) {
        best = w
        cols = c
      }
    }
    const rows = Math.ceil(n / cols)
    const bw = best
    const bh = bw * ASPECT
    const gap = bw * GAP
    const gridW = cols * bw + (cols - 1) * gap
    const gridH = rows * bh + (rows - 1) * gap
    // PowerPoint centers the tile grid inside the frame on both axes (napierone 0005
    // p7 measured: width-bound 3x2 grid sits with equal ~10% top/bottom margins)
    const xOff = (frameCx - gridW) / 2
    const yOff = (frameCy - gridH) / 2
    roots.forEach((node, i) => {
      const row = Math.floor(i / cols)
      const inRow = row === rows - 1 ? n - (rows - 1) * cols : cols
      const col = i - row * cols
      const rowW = inRow * bw + (inRow - 1) * gap
      const x = xOff + (gridW - rowW) / 2 + col * (bw + gap)
      const y = yOff + row * (bh + gap)
      // PowerPoint's tile autofit leaves generous vertical padding: wrapped text fits
      // about half the tile height (napierone 0005 measured ~17pt in a 110pt tile);
      // short single-line text keeps the normal cap
      const t = fitSizeW(bh * 0.5, bw, node.texts)
      sps.push(
        dgmSp(
          { x, y, cx: bw, cy: bh },
          colorOf(node, i),
          node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
        ),
      )
    })
  } else if (family === 'equation') {
    // equation1: operand circles joined by + and = operator glyphs (a + b = c)
    const n = roots.length
    const OP = 0.42
    const d = Math.min(frameCy * 0.92, frameCx / (n + (n - 1) * OP))
    const opW = d * OP
    const totalW = n * d + (n - 1) * opW
    const x0 = (frameCx - totalW) / 2
    const yC = (frameCy - d) / 2
    const opColor = typeof colors[0] === 'string' ? colors[0] : '#4472C4'
    roots.forEach((node, i) => {
      const x = x0 + i * (d + opW)
      sps.push(
        dgmSp(
          { x, y: yC, cx: d, cy: d },
          colorOf(node, i),
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSizeW(d * 0.72, d * 0.78, node.texts),
          })),
          { prst: 'ellipse' },
        ),
      )
      if (i < n - 1) {
        const g = d * 0.3
        sps.push(
          dgmSp(
            { x: x + d + (opW - g) / 2, y: yC + (d - g) / 2, cx: g, cy: g },
            dgmTint(opColor, 0.25),
            [],
            { prst: i === n - 2 ? 'mathEqual' : 'mathPlus' },
          ),
        )
      }
    })
  } else if (family === 'colProcess') {
    // lProcess1-style linear process: one column per top node — a colored header
    // block, then each child in its own tinted block, with a small connector dot
    // in every gap (all proportions measured against PowerPoint, napierone 0005 p8)
    const n = roots.length
    const gap = frameCx * 0.045
    const cw = (frameCx - gap * (n - 1)) / n
    const kMax = Math.max(...roots.map((r) => r.children.length), 1)
    // Columns fill ~78% of the frame height, roughly centered (napierone 0005 p8)
    const usedCy = frameCy * 0.78
    const yTop = (frameCy - usedCy) * 0.55
    const bh = usedCy / (1 + 1.48 * kMax) // header ≈ child-block height, gaps 0.48×
    const vGap = bh * 0.48
    roots.forEach((node, i) => {
      const x = i * (cw + gap)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : undefined
      if (!roots.some((r) => r.children.length)) {
        // Childless nodes render as the layout's background shape: a large tinted
        // rounded panel with dark top-anchored text (lProcess2 bgShp look)
        const pw = Math.min(cw, frameCy * 1.5)
        const pt = fitSizeW(frameCy * 0.25, pw, node.texts, 22)
        sps.push(
          dgmSp(
            { x: x + (cw - pw) / 2, y: frameCy * 0.06, cx: pw, cy: frameCy * 0.88 },
            baseHex ? dgmTint(baseHex, 0.22) : base,
            node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: pt })),
            { textColor: '#000000', anchor: 't', prst: 'roundRect', adj: 10000 },
          ),
        )
        return
      }
      const t = fitSizeW(bh * 0.9, cw, node.texts, 26)
      sps.push(
        dgmSp(
          { x, y: yTop, cx: cw, cy: bh },
          base,
          node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
        ),
      )
      node.children.forEach((kid, k) => {
        const y = yTop + bh + k * (vGap + bh)
        const dotD = bh * 0.14
        sps.push(
          dgmSp(
            { x: x + cw / 2 - dotD / 2, y: y + vGap / 2 - dotD / 2, cx: dotD, cy: dotD },
            base,
            [],
            { prst: 'ellipse' },
          ),
        )
        const kt = fitSizeW(bh * 0.7, cw, kid.texts, 17)
        sps.push(
          dgmSp(
            { x, y: y + vGap, cx: cw, cy: bh },
            baseHex ? dgmTint(baseHex, 0.25) : base,
            kid.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: kt })),
            { textColor: '#404040', prst: 'roundRect', adj: 8000 },
          ),
        )
      })
    })
  } else if (family === 'columns') {
    // Per top node: colored header (title) + tinted body (descendant bullets);
    // column width caps at 0.62 x column height and the group centers (PPT hList look)
    const n = roots.length
    const gap = frameCy * 0.055
    const availCy = frameCy * 0.92
    const y0 = frameCy * 0.04
    const cw = Math.min((frameCx - gap * (n - 1)) / n, availCy * 0.52)
    const x0 = (frameCx - (cw * n + gap * (n - 1))) / 2
    const headCy = availCy * 0.18
    roots.forEach((node, i) => {
      const x = x0 + i * (cw + gap)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : undefined
      const t = fitSize(headCy, Math.max(node.texts.length, 1), 20)
      sps.push(
        dgmSp(
          { x, y: y0, cx: cw, cy: headCy },
          base,
          node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
        ),
      )
      const bullets = dgmBulletLines(node)
      const bodyCy = availCy - headCy - frameCy * 0.01
      const b = fitSize(bodyCy, Math.max(bullets.length, 1), 16)
      sps.push(
        dgmSp(
          { x, y: y0 + headCy + frameCy * 0.01, cx: cw, cy: bodyCy },
          baseHex ? dgmTint(baseHex, 0.2) : base,
          bullets.map((l) => ({ text: l.text, lvl: l.lvl, sizePt: b })),
          { textColor: '#333333', align: 'l', anchor: 't' },
        ),
      )
    })
  } else if (family === 'tableList') {
    // Single parent banner on top, children as equal cells below
    const parent = roots[0]!
    const headCy = frameCy * 0.28
    sps.push(
      dgmSp(
        { x: 0, y: 0, cx: frameCx, cy: headCy },
        colorOf(parent, 0),
        parent.texts.map((t) => ({
          text: t,
          lvl: 0,
          sizePt: fitSize(headCy, Math.max(parent.texts.length, 1)),
        })),
      ),
    )
    const kids = parent.children.length ? parent.children : roots.slice(1)
    const n = Math.max(kids.length, 1)
    const gap = frameCx * 0.012
    const cw = (frameCx - gap * (n - 1)) / n
    kids.forEach((k, i) => {
      sps.push(
        dgmSp(
          { x: i * (cw + gap), y: headCy + frameCy * 0.012, cx: cw, cy: frameCy * 0.62 },
          colorOf(k, i + 1),
          k.texts.map((t) => ({
            text: t,
            lvl: 0,
            sizePt: fitSize(frameCy * 0.62, Math.max(k.texts.length, 1)),
          })),
        ),
      )
    })
    sps.push(
      dgmSp({ x: 0, y: frameCy * 0.945, cx: frameCx, cy: frameCy * 0.055 }, colorOf(parent, 0), []),
    )
  } else if (family === 'stacked') {
    // Rounded blocks stacked vertically: title + descendant bullets inside each
    const n = roots.length
    const gap = frameCy * 0.06
    const bh = (frameCy - gap * (n - 1)) / n
    roots.forEach((node, i) => {
      const bullets = dgmBulletLines(node)
      const nLines = node.texts.length + bullets.length
      const t = fitSize(bh, Math.max(nLines, 1))
      const lines = [
        ...node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t, bold: true })),
        ...bullets.map((l) => ({ text: l.text, lvl: l.lvl, sizePt: t * 0.8 })),
      ]
      sps.push(
        dgmSp({ x: 0, y: i * (bh + gap), cx: frameCx, cy: bh }, colorOf(node, i), lines, {
          prst: 'roundRect',
          align: 'l',
          anchor: 'ctr',
        }),
      )
    })
  } else if (family === 'hierarchy') {
    // Parent tiles in a row; each parent's children side by side beneath it
    const n = roots.length
    const gap = frameCx * 0.03
    const colW = (frameCx - gap * (n - 1)) / n
    const parentCy = frameCy * 0.42
    const childCy = frameCy * 0.48
    roots.forEach((node, i) => {
      const x = i * (colW + gap)
      sps.push(
        dgmSp(
          { x: x + colW * 0.06, y: 0, cx: colW * 0.88, cy: parentCy },
          colorOf(node, i),
          node.texts.map((t) => ({
            text: t,
            lvl: 0,
            sizePt: fitSize(parentCy, Math.max(node.texts.length, 1)),
          })),
          { prst: 'roundRect' },
        ),
      )
      const kids = node.children
      if (!kids.length) return
      const kgap = colW * 0.04
      const kw = (colW - kgap * (kids.length - 1)) / kids.length
      kids.forEach((k, j) => {
        sps.push(
          dgmSp(
            { x: x + j * (kw + kgap), y: frameCy - childCy, cx: kw, cy: childCy },
            colorOf(k, i),
            k.texts.map((t) => ({
              text: t,
              lvl: 0,
              sizePt: fitSize(childCy, Math.max(k.texts.length, 1), 20),
            })),
            { prst: 'roundRect' },
          ),
        )
      })
    })
  } else if (family === 'sideList') {
    // Vertical Block List: compact rows top-aligned — accent title box left, light bullet panel right
    const n = roots.length
    const gap = frameCy * 0.045
    const ih = Math.min((frameCy * 0.98 - gap * (n - 1)) / n, frameCy * 0.2)
    roots.forEach((node, i) => {
      const y = frameCy * 0.02 + i * (ih + gap)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : undefined
      const bullets = dgmBulletLines(node)
      if (bullets.length) {
        sps.push(
          dgmSp(
            { x: frameCx * 0.2, y, cx: frameCx * 0.38, cy: ih },
            baseHex ? dgmTint(baseHex, 0.16) : base,
            bullets.map((l) => ({
              text: l.text,
              lvl: l.lvl,
              sizePt: fitSize(ih, Math.max(bullets.length, 1), 15),
            })),
            { textColor: '#333333', align: 'l' },
          ),
        )
      }
      sps.push(
        dgmSp(
          { x: 0, y, cx: frameCx * 0.205, cy: ih },
          base,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(ih, Math.max(node.texts.length, 1), 20),
          })),
          { prst: 'roundRect' },
        ),
      )
    })
  } else if (family === 'stepped') {
    // vProcess5 (step-down process): boxes stagger right as they descend, a small down
    // arrow tucked into the gap under each box's trailing edge
    const n = roots.length
    const gapY = frameCy * 0.055
    const bh = (frameCy - gapY * (n - 1)) / n
    const bw = frameCx * 0.62
    const stepX = n > 1 ? (frameCx - bw) / (n - 1) : 0
    roots.forEach((node, i) => {
      const x = i * stepX
      const y = i * (bh + gapY)
      const texts = [...node.texts, ...dgmBulletLines(node).map((l) => l.text)]
      const t = fitSizeW(bh, bw, texts, 16)
      sps.push(
        dgmSp(
          { x, y, cx: bw, cy: bh },
          colorOf(node, i),
          texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
          { align: 'l' },
        ),
      )
      if (i < n - 1) {
        const ah = gapY * 0.95
        const aw = ah * 1.1
        const base = colorOf(node, i)
        sps.push(
          dgmSp(
            { x: x + bw * 0.78 - aw / 2, y: y + bh + gapY * 0.025, cx: aw, cy: ah },
            typeof base === 'string' ? dgmTint(base, 0.45) : '#BFBFBF',
            [],
            { prst: 'downArrow' },
          ),
        )
      }
    })
  } else if (family === 'chevronList') {
    // chevron2 (vertical chevron list): a down-pointing chevron accent per row on the
    // left, the node's bullets in an outlined rounded card on the right
    const n = roots.length
    const gap = frameCy * 0.045
    const ih = (frameCy - gap * (n - 1)) / n
    const chW = Math.min(frameCx * 0.16, ih * 0.75)
    roots.forEach((node, i) => {
      const y = i * (ih + gap)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : undefined
      // rotated 90deg: swap the box around the accent cell's center so it points down
      sps.push(
        dgmSp({ x: chW / 2 - ih / 2, y: y + ih / 2 - chW / 2, cx: ih, cy: chW }, base, [], {
          prst: 'chevron',
          rot: 5400000,
        }),
      )
      // label overlay stays horizontal (text inside the rotated shape would rotate)
      const t = fitSizeW(ih * 0.9, chW * 0.85, node.texts, 13)
      sps.push(
        dgmSp(
          { x: 0, y, cx: chW, cy: ih },
          '#FFFFFF',
          node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
          { noFill: true },
        ),
      )
      const bullets = dgmBulletLines(node)
      const b = fitSizeW(
        ih * 0.92,
        (frameCx - chW * 1.2) * 0.94,
        bullets.map((l) => l.text),
        13,
      )
      sps.push(
        dgmSp(
          { x: chW * 1.2, y, cx: frameCx - chW * 1.2, cy: ih },
          '#FFFFFF',
          bullets.map((l) => ({ text: l.text, lvl: l.lvl, sizePt: b })),
          {
            prst: 'roundRect',
            textColor: '#333333',
            align: 'l',
            stroke: baseHex ?? '#999999',
            adj: 10000,
          },
        ),
      )
    })
  } else if (family === 'chevronRow') {
    // One horizontal band of chevron arrows, vertically centered (chevron1)
    const flat = roots.flatMap((r) => [r, ...r.children])
    const n = flat.length
    const overlap = 0.18 // chevrons tuck into each other
    const ch = Math.min(frameCy * 0.34, (frameCx / (n - (n - 1) * overlap)) * 0.42)
    const cw = ch / 0.42
    const step = cw * (1 - overlap)
    const rowW = cw + step * (n - 1)
    const x0 = (frameCx - rowW) / 2
    const y = (frameCy - ch) / 2
    flat.forEach((node, i) => {
      sps.push(
        dgmSp(
          { x: x0 + i * step, y, cx: cw, cy: ch },
          colorOf(node, i),
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(ch, Math.max(node.texts.length, 1), 20),
          })),
          { prst: 'chevron' },
        ),
      )
    })
  } else if (family === 'arrowRing') {
    // arrow5 (cycle alg, rotPath=alongPath): downArrows on a ring all pointing at the
    // center, first at 12 o'clock going clockwise, tails on the ring's outer edge.
    // Sizes calibrated against PowerPoint at n=3 (box 209×185 px in a 213px-radius ring)
    // and n=16 (62×99): length = R·min(0.98, 4.66/n), aspect widens as the ring crowds.
    const n = Math.max(roots.length, 1)
    const R = Math.min(frameCx, frameCy) / 2
    const bh = R * Math.min(0.98, 4.66 / n)
    const aspect = Math.min(1.8, Math.max(0.8, 0.885 + (n - 3) * 0.055))
    const bw = bh * aspect
    const rc = R - bh / 2
    const cxr = frameCx / 2
    const cyr = frameCy / 2
    const sizePt = Math.max(5, Math.min(20, 2 + (bh / 12700) * 0.08))
    roots.forEach((node, i) => {
      const ang = -Math.PI / 2 + (i * 2 * Math.PI) / n
      const x = cxr + Math.cos(ang) * rc
      const y = cyr + Math.sin(ang) * rc
      sps.push(
        dgmSp(
          { x: x - bw / 2, y: y - bh / 2, cx: bw, cy: bh },
          colorOf(node, i),
          node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt })),
          {
            prst: 'downArrow',
            // Head shorter than the preset default (measured 29-36% of ss vs 50%)
            adjs: [
              { name: 'adj1', val: 50000 },
              { name: 'adj2', val: 32000 },
            ],
            rot: Math.round(((ang * 180) / Math.PI + 90) * 60000),
          },
        ),
      )
    })
  } else if (family === 'cycleMatrix') {
    // Cycle Matrix (cycle4): four quadrant wedges around the center, one corner child
    // card per quadrant, clockwise from top-left (geometry measured against PowerPoint:
    // R = 0.44 x frame height, cross gap ~3% of H, cards 0.333W x 0.316H inset 6.4% x)
    const nodes = roots.slice(0, 4)
    const cxr = frameCx / 2
    const cyr = frameCy / 2
    const R = frameCy * 0.44
    const gap = frameCy * 0.015
    const bw = frameCx * 0.333
    const bh = frameCy * 0.316
    const bx = frameCx * 0.064
    const quads = [
      { a1: 10800000, dx: -1, dy: -1, bxy: { x: bx, y: 0 } },
      { a1: 16200000, dx: 1, dy: -1, bxy: { x: frameCx - bx - bw, y: 0 } },
      { a1: 0, dx: 1, dy: 1, bxy: { x: frameCx - bx - bw, y: frameCy - bh } },
      { a1: 5400000, dx: -1, dy: 1, bxy: { x: bx, y: frameCy - bh } },
    ]
    const labelPt = Math.max(10, Math.min(24, (R / 12700) * 0.115))
    // Corner cards first: PowerPoint tucks them behind the wedge circle
    nodes.forEach((node, i) => {
      const q = quads[i]!
      const bullets = dgmBulletLines(node)
      const strokeColor = node.spPr
        ? (resolveColorNode(node.spPr['a:solidFill'], ctx) ?? colors[0]!)
        : colors[0]!
      sps.push(
        dgmSp(
          { x: q.bxy.x, y: q.bxy.y, cx: bw, cy: bh },
          '#FFFFFF',
          bullets.map((b) => ({
            text: b.text,
            lvl: b.lvl,
            sizePt: Math.max(8, Math.min(12, labelPt * 0.45)),
          })),
          {
            prst: 'roundRect',
            adj: 9000,
            stroke: strokeColor,
            align: 'l',
            anchor: 't',
            textColor: '#000000',
          },
        ),
      )
    })
    nodes.forEach((node, i) => {
      const q = quads[i]!
      const fill: string | { spPr: any } = node.spPr ? { spPr: node.spPr } : colors[0]!
      const wcx = cxr + q.dx * gap
      const wcy = cyr + q.dy * gap
      sps.push(
        dgmSp({ x: wcx - R, y: wcy - R, cx: 2 * R, cy: 2 * R }, fill, [], {
          prst: 'pie',
          adjs: [
            { name: 'adj1', val: q.a1 },
            { name: 'adj2', val: q.a1 + 5400000 },
          ],
        }),
      )
      // Quadrant label sits halfway out along the quadrant diagonal
      const lw = R * 0.9
      const lh = labelPt * 12700 * 1.6
      sps.push(
        dgmSp(
          {
            x: wcx + q.dx * R * 0.5 - lw / 2,
            y: wcy + q.dy * R * 0.5 - lh / 2,
            cx: lw,
            cy: lh,
          },
          '#FFFFFF',
          node.texts.filter(Boolean).map((t) => ({ text: t, lvl: 0, sizePt: labelPt })),
          { noFill: true },
        ),
      )
    })
    // Center hub: white ring (stand-in for PowerPoint's circular-arrows glyph)
    const r0 = frameCy * 0.07
    sps.push(
      dgmSp({ x: cxr - r0, y: cyr - r0, cx: 2 * r0, cy: 2 * r0 }, '#FFFFFF', [], {
        prst: 'donut',
        adj: 28000,
      }),
    )
  } else if (family === 'cycle') {
    // Nodes on a circle; radial* = big center circle with satellite circles touching it
    const central = layoutId != null && /^radial/.test(layoutId)
    const ring = central ? (roots[0]!.children.length ? roots[0]!.children : roots.slice(1)) : roots
    const n = Math.max(ring.length, 1)
    const cxr = frameCx / 2
    const cyr = frameCy / 2
    if (central) {
      const minDim = Math.min(frameCx, frameCy)
      const R = minDim * 0.28
      const r = minDim * 0.17
      const base = colors[0] ?? '#4472C4'
      const light = dgmTint(base, 0.45)
      const circle = (node: DgmTreeNode, cx0: number, cy0: number, rad: number, cap: number) =>
        dgmSp(
          { x: cx0 - rad, y: cy0 - rad, cx: rad * 2, cy: rad * 2 },
          light,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(rad * 2, Math.max(node.texts.length, 1) * 1.6, cap),
          })),
          { prst: 'ellipse', textColor: '#333333' },
        )
      ring.forEach((node, i) => {
        const ang = -Math.PI / 2 + (i * 2 * Math.PI) / n
        sps.push(
          circle(
            node,
            cxr + Math.cos(ang) * (R + r * 0.82),
            cyr + Math.sin(ang) * (R + r * 0.82),
            r,
            20,
          ),
        )
      })
      sps.push(circle(roots[0]!, cxr, cyr, R, 26))
    } else {
      const bw = Math.min(frameCx / 3.6, frameCy / 2.6)
      const bh = bw * 0.6
      const rx = frameCx / 2 - bw / 2
      const ry = frameCy / 2 - bh / 2
      ring.forEach((node, i) => {
        const ang = -Math.PI / 2 + (i * 2 * Math.PI) / n
        const x = cxr + Math.cos(ang) * rx
        const y = cyr + Math.sin(ang) * ry
        sps.push(
          dgmSp(
            { x: x - bw / 2, y: y - bh / 2, cx: bw, cy: bh },
            colorOf(node, i),
            node.texts.map((tx) => ({
              text: tx,
              lvl: 0,
              sizePt: fitSize(bh, Math.max(node.texts.length, 1), 18),
            })),
            { prst: 'roundRect' },
          ),
        )
      })
    }
  } else if (family === 'orgChart') {
    // Constraint interpreter: factors and branch rules come from the layout part
    // (see dgm-hier.ts); connectors render as thin rects like the other families
    const cons = parseHierConstraints(layoutXml)
    const geo = layoutHierTree(roots, cons, frameCx, frameCy)
    if (geo) {
      const lineW = Math.max(frameCx * 0.0012, 9525)
      const lineColor = typeof colors[0] === 'string' ? colors[0]! : '#4472C4'
      // primFontSz op=equ: every node box shares the smallest fitting size
      const withText = geo.boxes.filter((b) => b.node.texts.length)
      const sizePt = withText.length
        ? Math.min(...withText.map((b) => fitSizeW(b.h, b.w, b.node.texts, cons.fontMax)))
        : cons.fontMax
      for (const ln of geo.lines)
        sps.push(
          dgmSp(
            { x: ln.x - lineW / 2, y: ln.y - lineW / 2, cx: ln.cx + lineW, cy: ln.cy + lineW },
            lineColor,
            [],
          ),
        )
      for (const b of geo.boxes)
        sps.push(
          dgmSp(
            { x: b.x, y: b.y, cx: b.w, cy: b.h },
            colorOf(b.node as DgmTreeNode, 0),
            b.node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt })),
          ),
        )
    }
  } else if (family === 'cards') {
    // bList cards: outlined white card with child bullets, accent footer strip with the parent title
    const n = roots.length
    const GAP = 0.14
    const ASPECT = 1.05
    const availCy = frameCy * 0.96
    let cols = 1
    let best = 0
    for (let c = 1; c <= n; c++) {
      const r = Math.ceil(n / c)
      const w = Math.min(frameCx / (c + (c - 1) * GAP), availCy / (r * ASPECT + (r - 1) * GAP))
      if (w > best) {
        best = w
        cols = c
      }
    }
    const rows = Math.ceil(n / cols)
    const bw = best
    const bh = bw * ASPECT
    const gap = bw * GAP
    const gridW = cols * bw + (cols - 1) * gap
    const gridH = rows * bh + (rows - 1) * gap
    const y00 = (frameCy - gridH) / 2
    roots.forEach((node, i) => {
      const row = Math.floor(i / cols)
      const col = i - row * cols
      const x = (frameCx - gridW) / 2 + col * (bw + gap)
      const y = y00 + row * (bh + gap)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : '#4472C4'
      const bullets = dgmBulletLines(node)
      const footCy = bh * 0.28
      sps.push(
        dgmSp(
          { x, y, cx: bw, cy: bh - footCy },
          base,
          bullets.map((l) => ({
            text: l.text,
            lvl: l.lvl,
            sizePt: fitSize(bh - footCy, Math.max(bullets.length, 1) * 2, 14),
          })),
          { textColor: '#333333', align: 'l', anchor: 't', noFill: true, stroke: baseHex },
        ),
      )
      sps.push(
        dgmSp(
          { x, y: y + bh - footCy, cx: bw, cy: footCy },
          base,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(footCy, Math.max(node.texts.length, 1), 12),
          })),
          { align: 'l' },
        ),
      )
      const r = footCy * 0.55
      sps.push(
        dgmSp(
          { x: x + bw - r * 1.6, y: y + bh - footCy - r * 0.45, cx: r * 2, cy: r * 2 },
          baseHex ? dgmTint(baseHex, 0.35) : base,
          [],
          { prst: 'ellipse' },
        ),
      )
    })
  } else if (family === 'arrowBands') {
    // process4 (Detailed Process, lin fromB): full-width bands stacked top-down. Every
    // band but the last is a downArrowCallout 1.538x the height of the closing rect;
    // bands overlap by 0.015 (negative sp). Header text sits in the callout's top
    // 0.351 (rect: 0.54), the children fill 0.351..0.65 (rect: 0.52..0.98) side by
    // side. PowerPoint paints the closing rect with node1 slot 0 and every callout
    // with slot 1 (measured on a PowerPoint deck); child cells are fgAccFollowNode1.
    const n = roots.length
    const OVER = 0.015
    const unit = frameCy / (1 + 1.538 * (n - 1) - OVER * (n - 1))
    const stroke = '#FFFFFF'
    const node1 = labelFills.get('node1') ?? colors
    const cellFill = labelFills.get('fgAccFollowNode1')?.[0] ?? dgmTint(colors[0]!, 0.35)
    const heads: Array<{
      node: DgmTreeNode
      box: { x: number; y: number; cx: number; cy: number }
    }> = []
    const cells: Array<{
      node: DgmTreeNode
      box: { x: number; y: number; cx: number; cy: number }
    }> = []
    let y = 0
    roots.forEach((node, i) => {
      const last = i === n - 1
      const bh = last ? unit : unit * 1.538
      const kids = node.children
      const base = node.spPr ? { spPr: node.spPr } : node1[last ? 0 : 1 % node1.length]!
      sps.push(
        dgmSp({ x: 0, y, cx: frameCx, cy: bh }, base, [], {
          prst: last ? 'rect' : 'downArrowCallout',
          stroke,
        }),
      )
      const headCy = kids.length ? bh * (last ? 0.54 : 0.351) : bh * (last ? 1 : 0.65)
      heads.push({ node, box: { x: 0, y, cx: frameCx, cy: headCy } })
      if (kids.length) {
        const top = y + bh * (last ? 0.52 : 0.351)
        const cy = bh * (last ? 0.46 : 0.299)
        const cw = frameCx / kids.length
        kids.forEach((kid, k) => {
          cells.push({ node: kid, box: { x: k * cw, y: top, cx: cw, cy } })
        })
      }
      y += bh - unit * OVER
    })
    // primFontSz op=equ: all headers share one size, all cells share one size
    const headPt = Math.min(
      ...heads.map((h) => h.node.sizePt ?? fitSizeW(h.box.cy * 0.78, h.box.cx, h.node.texts, 65)),
    )
    const cellPt = cells.length
      ? Math.min(
          ...cells.map(
            (c) => c.node.sizePt ?? fitSizeW(c.box.cy * 0.8, c.box.cx, c.node.texts, 65),
          ),
        )
      : 0
    for (const c of cells)
      sps.push(
        dgmSp(
          c.box,
          cellFill,
          c.node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: cellPt })),
          { stroke, textColor: '#000000' },
        ),
      )
    for (const h of heads)
      sps.push(
        dgmSp(
          h.box,
          '#000000',
          h.node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: headPt })),
          { noFill: true },
        ),
      )
  } else if (family === 'procCards') {
    // process cards: items in a row — accent title box, outlined child panel offset
    // below-right, small arrow between items
    const n = roots.length
    const gapX = frameCx * 0.1
    const iw = (frameCx - gapX * (n - 1)) / n
    const ih = Math.min(frameCy * 0.5, iw * 1.1)
    const y00 = (frameCy - ih) / 2
    roots.forEach((node, i) => {
      const x = i * (iw + gapX)
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : '#4472C4'
      const titleCy = ih * 0.42
      sps.push(
        dgmSp(
          { x, y: y00, cx: iw * 0.62, cy: titleCy },
          base,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(titleCy, Math.max(node.texts.length, 1), 18),
          })),
          { prst: 'roundRect', align: 'l' },
        ),
      )
      const bullets = dgmBulletLines(node)
      sps.push(
        dgmSp(
          { x: x + iw * 0.14, y: y00 + titleCy * 0.62, cx: iw * 0.66, cy: ih - titleCy * 0.62 },
          base,
          bullets.map((l) => ({
            text: l.text,
            lvl: l.lvl,
            sizePt: fitSize(ih - titleCy, Math.max(bullets.length, 1) * 1.6, 15),
          })),
          {
            prst: 'roundRect',
            textColor: '#333333',
            align: 'l',
            anchor: 't',
            noFill: true,
            stroke: baseHex,
          },
        ),
      )
      if (i < n - 1) {
        const aw = gapX * 0.55
        sps.push(
          dgmSp(
            { x: x + iw + (gapX - aw) / 2, y: y00 + titleCy * 0.28, cx: aw, cy: titleCy * 0.45 },
            baseHex ? dgmTint(baseHex, 0.45) : base,
            [],
            { prst: 'rightArrow' },
          ),
        )
      }
    })
  } else if (family === 'pyramid') {
    // Pyramid: single node = full triangle; several = triangle apex + widening trapezoid rows
    const items = roots
    const n = items.length
    const w0 = Math.min(frameCx * 0.62, frameCy * 1.05)
    const x0 = (frameCx - w0) / 2
    const rowH = frameCy / n
    // Side edges stay collinear: each trapezoid's per-side inset is w0/(2n),
    // expressed through the preset's adj (inset = min(w,h) * adj / 100000)
    items.forEach((node, i) => {
      const botW = (w0 * (i + 1)) / n
      const lines = node.texts.map((tx) => ({
        text: tx,
        lvl: 0,
        sizePt: fitSize(rowH, Math.max(node.texts.length, 1), 22),
      }))
      if (i === 0) {
        sps.push(
          dgmSp({ x: x0 + (w0 - botW) / 2, y: 0, cx: botW, cy: rowH }, colorOf(node, i), lines, {
            prst: 'triangle',
            textColor: '#333333',
          }),
        )
      } else {
        const inset = w0 / (2 * n)
        const adj = (inset / Math.min(botW, rowH)) * 100000
        sps.push(
          dgmSp(
            { x: x0 + (w0 - botW) / 2, y: i * rowH, cx: botW, cy: rowH },
            colorOf(node, i),
            lines,
            { prst: 'trapezoid', textColor: '#333333', adj },
          ),
        )
      }
    })
  } else if (family === 'strips') {
    // Picture strips: stacked outlined rows with a large dark label
    const n = roots.length
    const gap = frameCy * 0.05
    const ih = (frameCy - gap * (n - 1)) / n
    const x = frameCx * 0.2
    const w = frameCx * 0.45
    roots.forEach((node, i) => {
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : '#4472C4'
      sps.push(
        dgmSp(
          { x, y: i * (ih + gap), cx: w, cy: ih },
          base,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(ih, Math.max(node.texts.length, 1) * 1.4, 24),
          })),
          { textColor: '#333333', align: 'l', noFill: true, stroke: baseHex },
        ),
      )
    })
  } else if (family === 'pictureList') {
    // Picture List: a light container with per-item picture boxes on top,
    // per-item text columns (title + child bullets) below
    const n = roots.length
    const contCy = frameCy * 0.44
    const cont = colors[0] ? dgmTint(colors[0], 0.25) : '#DCE3F2'
    sps.push(dgmSp({ x: 0, y: 0, cx: frameCx, cy: contCy }, cont, [], { prst: 'roundRect' }))
    const gap = frameCx * 0.03
    const cw = (frameCx - gap * (n - 1) - frameCx * 0.04) / n
    roots.forEach((node, i) => {
      const x = frameCx * 0.02 + i * (cw + gap)
      sps.push(
        dgmSp(
          { x, y: contCy * 0.12, cx: cw, cy: contCy * 0.76 },
          colors[0] ? dgmTint(colors[0], 0.12) : '#E8ECF7',
          [],
          { prst: 'roundRect' },
        ),
      )
      const bullets = dgmBulletLines(node)
      const bodyCy = frameCy - contCy - frameCy * 0.02
      const t = fitSize(bodyCy, Math.max(node.texts.length + bullets.length, 1), 18)
      sps.push(
        dgmSp(
          { x, y: contCy + frameCy * 0.02, cx: cw, cy: bodyCy },
          colorOf(node, i),
          [
            ...node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
            ...bullets.map((l) => ({ text: l.text, lvl: l.lvl, sizePt: t * 0.85 })),
          ],
          { prst: 'roundRect', align: 'l', anchor: 't' },
        ),
      )
    })
  } else if (family === 'ruleArrow') {
    // hProcess3 (linear rule): one big frame-wide rightArrow, top-node texts spread
    // across the shaft (PowerPoint measured: arrow 90% of frame height centered,
    // shaft 40% of the arrow box, head ≈ 25% of the width)
    const n = Math.max(roots.length, 1)
    const ah = frameCy * 0.9
    const ay = (frameCy - ah) / 2
    const headLen = Math.min(frameCx * 0.255, ah * 0.554)
    sps.push(
      dgmSp({ x: 0, y: ay, cx: frameCx, cy: ah }, colorOf(roots[0]!, 0), [], {
        prst: 'rightArrow',
        adjs: [
          { name: 'adj1', val: 40400 },
          { name: 'adj2', val: Math.round((headLen / Math.min(frameCx, ah)) * 100000) },
        ],
      }),
    )
    const bodyW = frameCx - headLen
    const slot = bodyW / n
    const shaftH = ah * 0.404
    roots.forEach((node, i) => {
      sps.push(
        dgmSp(
          { x: i * slot, y: ay + (ah - shaftH) / 2, cx: slot, cy: shaftH },
          '#FFFFFF',
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(shaftH, Math.max(node.texts.length, 1), 26),
            bold: true,
          })),
          { noFill: true },
        ),
      )
    })
  } else if (family === 'boxList') {
    // Vertical Box List (PowerPoint measured on smartart-linear-rule-vert): per item a
    // rounded title pill (69% width, inset 5.3%) over a full-width outlined body panel
    // that starts at the pill's vertical middle and runs to just above the next pill
    const n = roots.length
    const pitch = frameCy / Math.max(n, 1)
    roots.forEach((node, i) => {
      const y = i * pitch + pitch * 0.04
      const base = colorOf(node, i)
      const baseHex = typeof base === 'string' ? base : undefined
      const titleCy = pitch * 0.7
      sps.push(
        dgmSp(
          { x: frameCx * 0.053, y, cx: frameCx * 0.692, cy: titleCy },
          base,
          node.texts.map((tx) => ({
            text: tx,
            lvl: 0,
            sizePt: fitSize(titleCy, Math.max(node.texts.length, 1) * 2, 14),
          })),
          { prst: 'roundRect', align: 'l' },
        ),
      )
      const bullets = dgmBulletLines(node)
      const bodyCy = titleCy * 0.9
      sps.push(
        dgmSp(
          { x: 0, y: y + titleCy * 0.5, cx: frameCx, cy: bodyCy },
          base,
          bullets.map((l) => ({
            text: l.text,
            lvl: l.lvl,
            sizePt: fitSize(bodyCy, Math.max(bullets.length, 1), 16),
          })),
          {
            textColor: '#333333',
            align: 'l',
            anchor: 't',
            noFill: true,
            stroke: baseHex ?? '#4472C4',
          },
        ),
      )
    })
  } else {
    // blocks: top-node tile grid with descendant bullet text inside each tile
    const n = roots.length
    const GAP = 0.115
    const ASPECT = 0.62
    const availCy = frameCy * 0.98
    let cols = 1
    let best = 0
    for (let c = 1; c <= n; c++) {
      const r = Math.ceil(n / c)
      const w = Math.min(frameCx / (c + (c - 1) * GAP), availCy / (r * ASPECT + (r - 1) * GAP))
      if (w > best) {
        best = w
        cols = c
      }
    }
    const rows = Math.ceil(n / cols)
    const bw = best
    const bh = bw * ASPECT
    const gap = bw * GAP
    const gridW = cols * bw + (cols - 1) * gap
    const gridH = rows * bh + (rows - 1) * gap
    // PowerPoint centers the tile grid inside the frame on both axes (napierone 0005
    // p7 measured: width-bound 3x2 grid sits with equal ~10% top/bottom margins)
    const xOff = (frameCx - gridW) / 2
    const yOff = (frameCy - gridH) / 2
    roots.forEach((node, i) => {
      const row = Math.floor(i / cols)
      const inRow = row === rows - 1 ? n - (rows - 1) * cols : cols
      const col = i - row * cols
      const rowW = inRow * bw + (inRow - 1) * gap
      const x = xOff + (gridW - rowW) / 2 + col * (bw + gap)
      const y = yOff + row * (bh + gap)
      const bullets = dgmBulletLines(node)
      const t = fitSizeW(bh, bw, [...node.texts, ...bullets.map((l) => l.text)])
      const lines = [
        ...node.texts.map((tx) => ({ text: tx, lvl: 0, sizePt: t })),
        ...bullets.map((l) => ({ text: l.text, lvl: l.lvl, sizePt: t * 0.8 })),
      ]
      sps.push(
        dgmSp({ x, y, cx: bw, cy: bh }, colorOf(node, i), lines, { align: 'l', anchor: 'ctr' }),
      )
    })
  }

  const anchor: ByteAnchor = { spIndex: -1, originalXml: '', range: [0, 0] }
  const out: SlideElement[] = []
  for (const sp of sps) {
    const el = parseSpShape(sp, anchor, ctx)
    if (el.type !== 'passthrough') out.push(el)
  }
  return out
}

/** Text of one dgm:pt (paragraph strings of dgm:t). */
function collectDgmTexts(pt: any): string[] {
  const body = pt?.['dgm:t']
  if (!body || typeof body !== 'object') return []
  const paras: any[] = Array.isArray(body['a:p']) ? body['a:p'] : body['a:p'] ? [body['a:p']] : []
  const out: string[] = []
  for (const p of paras) {
    const runs: any[] = Array.isArray(p?.['a:r']) ? p['a:r'] : p?.['a:r'] ? [p['a:r']] : []
    const t = runs
      .map((r) => {
        const v = r?.['a:t']
        return typeof v === 'string' ? v : String(v?.['#text'] ?? '')
      })
      .join('')
    if (t) out.push(t)
  }
  return out
}

/** Explicit sz (pt) of the first run of a dgm:pt text, if authored. */
function collectDgmRunSize(pt: any): number | undefined {
  const body = pt?.['dgm:t']
  if (!body || typeof body !== 'object') return undefined
  const p = Array.isArray(body['a:p']) ? body['a:p'][0] : body['a:p']
  const r = Array.isArray(p?.['a:r']) ? p['a:r'][0] : p?.['a:r']
  const sz = parseInt(r?.['a:rPr']?.['@_sz'], 10)
  return sz > 0 ? sz / 100 : undefined
}

function findDescendantPic(node: any, depth = 0): any | undefined {
  if (!node || typeof node !== 'object' || depth > 6) return undefined
  const pics = node['p:pic']
  if (Array.isArray(pics) && pics.length) return pics[0]
  for (const [k, v] of Object.entries(node)) {
    if (k.startsWith('@_')) continue
    for (const child of Array.isArray(v) ? v : [v]) {
      const found = findDescendantPic(child, depth + 1)
      if (found) return found
    }
  }
  return undefined
}

// ── Table (a:tbl) ───────────────────────────────────────────────────

/** xsd:boolean attributes: PowerPoint writes "1", third-party writers emit
 *  "true"/"True" — both must enable table flags and merges. */
const xsdBool = (v: unknown): boolean => {
  const s = String(v ?? '').toLowerCase()
  return s === '1' || s === 'true'
}

function parseTable(
  node: any,
  tbl: any,
  anchor: ByteAnchor,
  ctx: ParseContext,
): TableElement | null {
  const gridRaw = tbl['a:tblGrid']?.['a:gridCol']
  const gridCols: any[] = Array.isArray(gridRaw) ? gridRaw : gridRaw ? [gridRaw] : []
  const colWidths = gridCols.map((g) => intOr(g['@_w'], 0))
  const trsRaw = tbl['a:tr']
  const trs: any[] = Array.isArray(trsRaw) ? trsRaw : trsRaw ? [trsRaw] : []
  if (!colWidths.length || !trs.length) return null

  // Table style: the styleId referenced by tblPr (embedded definition or PowerPoint built-in style)
  const tblPr = tbl['a:tblPr'] ?? {}
  const styleIdRaw = tblPr['a:tableStyleId']
  const styleId = typeof styleIdRaw === 'string' ? styleIdRaw : styleIdRaw?.['#text']
  // No tableStyleId and no cell of its own defines a border: PowerPoint draws "No Style,
  // Table Grid" (all-dk1 lines). Any explicit <a:lnX> (even w="0" / noFill) leaves the
  // table line-less instead (probe: four prod decks)
  const cellsDefineLines = trs.some((tr) => {
    const tcs = tr?.['a:tc']
    return (Array.isArray(tcs) ? tcs : tcs ? [tcs] : []).some((tc: any) =>
      ['a:lnL', 'a:lnR', 'a:lnT', 'a:lnB'].some((k) => tc?.['a:tcPr']?.[k] !== undefined),
    )
  })
  const styleDef = resolveTableStyle(
    styleId ?? (cellsDefineLines ? undefined : '{5940675A-B579-460E-94D1-54222C63F5DA}'),
    ctx.tableStyles,
    ctx.theme,
  )
  // <a:tblBg>: direct fill, or a fillRef instantiated from the theme fill styles
  let bgFill = styleDef?.tblBg
  if (!bgFill && styleDef?.tblBgRef) {
    const { idx, phClr } = styleDef.tblBgRef
    const tpl =
      idx > 1000 ? ctx.theme?.bgFillStyles?.[idx - 1001] : ctx.theme?.fillStyles?.[idx - 1]
    bgFill = tpl
      ? parseFill(tpl, { ...ctx, phClr, mediaRels: ctx.themeMediaRels ?? ctx.mediaRels })
      : undefined
    if (!bgFill && phClr) bgFill = { type: 'solid', color: phClr }
  }
  const flags: TableStyleFlags = {
    firstRow: xsdBool(tblPr['@_firstRow']),
    lastRow: xsdBool(tblPr['@_lastRow']),
    firstCol: xsdBool(tblPr['@_firstCol']),
    lastCol: xsdBool(tblPr['@_lastCol']),
    bandRow: xsdBool(tblPr['@_bandRow']),
    bandCol: xsdBool(tblPr['@_bandCol']),
  }

  const nRows = trs.length
  const nCols = colWidths.length
  const rowHeights = trs.map((tr) => intOr(tr['@_h'], 0))
  const rows: TableCell[][] = trs.map((tr, r) => {
    const tcsRaw = tr['a:tc']
    const tcs: any[] = Array.isArray(tcsRaw) ? tcsRaw : tcsRaw ? [tcsRaw] : []
    const gridCols = tableRowGridCols(
      tcs.map((tc) => ({
        gridSpan: tc['@_gridSpan'] ? parseInt(tc['@_gridSpan'], 10) || 1 : 1,
        merged: xsdBool(tc['@_hMerge']) || xsdBool(tc['@_vMerge']),
      })),
    )
    return tcs.map((tc, i) => {
      const c = gridCols[i]!
      const part = styleDef ? cellPartStyle(styleDef, flags, r, c, nRows, nCols) : undefined
      const inside = styleDef ? cellStyleBorders(styleDef, flags, r, c, nRows, nCols) : undefined
      return parseTableCell(tc, ctx, part, inside)
    })
  })

  return {
    id: uid('tbl'),
    type: 'table',
    anchor,
    transform: parseXfrm(node['p:xfrm']),
    name: node['p:nvGraphicFramePr']?.['p:cNvPr']?.['@_name'],
    colWidths,
    rowHeights,
    rows,
    ...(styleId ? { styleId } : {}),
    styleFlags: { ...flags },
    ...(xsdBool(tblPr['@_rtl']) ? { rtl: true } : {}),
    ...(bgFill && bgFill.type !== 'none' ? { bgFill } : {}),
  }
}

function parseTableCell(
  tc: any,
  ctx: ParseContext,
  part?: TablePartStyle,
  inside?: { l?: Stroke; r?: Stroke; t?: Stroke; b?: Stroke },
): TableCell {
  const tcPr = tc['a:tcPr'] ?? {}
  const cell: TableCell = {}

  if (tc['a:txBody']) {
    // Table-style text defaults (bold white header text etc.) injected at the end of the inheritance chain
    const styleChain: TextStyleLevels[] = []
    if (part && (part.bold !== undefined || part.textColor || part.fontRef || part.font)) {
      const level: TextStyleLevels['levels'][number] = {
        ...(part.bold !== undefined ? { bold: part.bold } : {}),
        ...(part.textColor ? { color: part.textColor } : {}),
      }
      // fontRef picks the theme scheme as unresolved refs so a run re-resolves +mn-ea with
      // its own script (ja-JP cells on a built-in style set kana in the theme's Jpan font,
      // not in the master's Latin <a:ea>; PowerPoint ranks tcTxStyle above those defaults)
      if (part.fontRef) {
        const pre = part.fontRef === 'major' ? '+mj' : '+mn'
        const latinFont = resolveFontRef(`${pre}-lt`, ctx.theme)
        const eaFont = resolveFontRef(`${pre}-ea`, ctx.theme)
        const csFont = resolveFontRef(`${pre}-cs`, ctx.theme)
        if (latinFont) Object.assign(level, { latinFont, latinFontRef: `${pre}-lt` })
        if (eaFont) Object.assign(level, { eaFont, eaFontRef: `${pre}-ea` })
        if (csFont) Object.assign(level, { csFont, csFontRef: `${pre}-cs` })
      }
      if (part.font?.latin) {
        level.latinFont = part.font.latin
        delete level.latinFontRef
      }
      if (part.font?.ea) {
        level.eaFont = part.font.ea
        delete level.eaFontRef
      }
      if (part.font?.cs) {
        level.csFont = part.font.cs
        delete level.csFontRef
      }
      styleChain.push({ levels: [level], src: 'table style' })
    }
    // Cell text without its own size sits on presentation.xml defaultTextStyle like any
    // non-placeholder shape (Google Slides export: 14pt default, PowerPoint draws 14pt)
    if (ctx.defaultTextStyle)
      styleChain.push({ ...ctx.defaultTextStyle, src: 'presentation defaultTextStyle' })
    const text = parseTextBody(tc['a:txBody'], ctx, styleChain)
    // Cell vertical alignment and insets come from tcPr (bodyPr is usually empty in tables)
    const anchorMap: Record<string, TextBody['anchor']> = { t: 'top', ctr: 'middle', b: 'bottom' }
    if (tcPr['@_anchor']) text.anchor = anchorMap[tcPr['@_anchor']]
    if (String(tcPr['@_anchorCtr']) === '1' || tcPr['@_anchorCtr'] === 'true') text.anchorCtr = true
    text.insets = {
      l: intOr(tcPr['@_marL'], 91440),
      r: intOr(tcPr['@_marR'], 91440),
      t: intOr(tcPr['@_marT'], 45720),
      b: intOr(tcPr['@_marB'], 45720),
    }
    const vert = tcPr['@_vert']
    if (vert === 'vert' || vert === 'vert270' || vert === 'wordArtVert' || vert === 'eaVert')
      text.vert = vert
    cell.text = text
  }

  // Fill: explicit tcPr fill > table-style region fill; an explicit <a:noFill/> means
  // transparent and still overrides the style fill (only an absent fill falls through)
  const fill = parseFill(tcPr, ctx)
  if (fill) {
    if (fill.type !== 'none') cell.fill = fill
  } else if (part?.fill) cell.fill = part.fill

  const cell3D = tcPr['a:cell3D']
  if (cell3D && typeof cell3D === 'object') {
    const bv = cell3D['a:bevel']
    const preset = bv?.['@_prst']
    const dir = cell3D['a:lightRig']?.['@_dir']
    cell.bevel = {
      widthEmu: intOr(bv?.['@_w'], 76200),
      ...(preset ? { preset } : {}),
      ...(dir ? { lightDir: dir } : {}),
    }
  }

  // Borders on four edges: a:lnL/R/T/B share a:ln's structure, so reuse parseStroke; style inside-borders as fallback
  const borders: TableCellBorders = {}
  // an explicit <a:noFill/> edge switches the table style's line off
  const cleared = new Set<keyof TableCellBorders>()
  for (const [key, tag] of [
    ['l', 'a:lnL'],
    ['r', 'a:lnR'],
    ['t', 'a:lnT'],
    ['b', 'a:lnB'],
  ] as const) {
    const ln = tcPr[tag]
    if (!ln || typeof ln !== 'object') continue
    // PowerPoint ignores a zero-width cell border and draws the table style's
    // line instead; a shape outline at w="0" is a hairline, a cell border is not
    if (ln['@_w'] === '0' && !('a:noFill' in ln)) continue
    const stroke = parseStroke({ 'a:ln': ln }, ctx)
    if (stroke) borders[key] = stroke
    else if (stroke === null) cleared.add(key)
  }
  for (const k of ['l', 'r', 't', 'b'] as const) {
    if (inside?.[k] && !borders[k] && !cleared.has(k)) borders[k] = inside[k]
  }
  if (Object.keys(borders).length) cell.borders = borders

  const gridSpan = tc['@_gridSpan'] ? parseInt(tc['@_gridSpan'], 10) : undefined
  const rowSpan = tc['@_rowSpan'] ? parseInt(tc['@_rowSpan'], 10) : undefined
  if (gridSpan && gridSpan > 1) cell.gridSpan = gridSpan
  if (rowSpan && rowSpan > 1) cell.rowSpan = rowSpan
  if (xsdBool(tc['@_hMerge']) || xsdBool(tc['@_vMerge'])) cell.merged = true

  return cell
}

function passthrough(
  anchor: ByteAnchor,
  kind: PassthroughElement['kind'],
  node: any,
): PassthroughElement {
  const spPr = node?.['p:spPr'] ?? node?.['p:grpSpPr']
  const transform = parseXfrm(spPr?.['a:xfrm'])
  return { id: uid('pt'), type: 'passthrough', anchor, transform, kind }
}

// ── Geometry ─────────────────────────────────────────────────────────

function parseXfrm(xfrm: any): Transform {
  const zero: Transform = {
    offset: { x: 0, y: 0, cx: 0, cy: 0 },
    rot: 0,
    flipH: false,
    flipV: false,
  }
  if (!xfrm) return zero
  const off = xfrm['a:off']
  const ext = xfrm['a:ext']
  return {
    offset: {
      x: off ? parseInt(off['@_x'], 10) || 0 : 0,
      y: off ? parseInt(off['@_y'], 10) || 0 : 0,
      cx: ext ? parseInt(ext['@_cx'], 10) || 0 : 0,
      cy: ext ? parseInt(ext['@_cy'], 10) || 0 : 0,
    },
    rot: xfrm['@_rot'] ? parseInt(xfrm['@_rot'], 10) || 0 : 0,
    flipH: xfrm['@_flipH'] === '1' || xfrm['@_flipH'] === 'true',
    flipV: xfrm['@_flipV'] === '1' || xfrm['@_flipV'] === 'true',
  }
}

function lacksExt(xfrm: any): boolean {
  return !xfrm || !xfrm['a:ext']
}

/** Placeholder <a:xfrm> with <a:off> but no <a:ext>: keep the offset, size comes from the layout/master. */
function withInheritedExt(xfrm: any, own: Transform, inherited: Transform): Transform {
  if (!xfrm) return inherited
  return {
    ...own,
    offset: { ...own.offset, cx: inherited.offset.cx, cy: inherited.offset.cy },
  }
}

// ── Fill ─────────────────────────────────────────────────────────────

/**
 * Picture brightness/contrast (attribute per-100k -> -1..1): the legacy <a:lum>,
 * or the <a14:brightnessContrast> PowerPoint itself writes into the blip's
 * imgProps extension, which is the one it shows when both are present.
 */
function parseLum(blipNode: any): { bright: number; contrast: number } | undefined {
  const lum = imgPropsBrightnessContrast(blipNode) ?? blipNode?.['a:lum']
  if (lum === undefined) return undefined
  const attrs = lum && typeof lum === 'object' ? lum : {}
  const pct = (v: unknown) =>
    Math.max(-1, Math.min(1, (v != null ? parseInt(String(v), 10) || 0 : 0) / 100000))
  const bright = pct(attrs['@_bright'])
  const contrast = pct(attrs['@_contrast'])
  if (!bright && !contrast) return undefined
  return { bright, contrast }
}

function imgPropsLayerId(blipNode: any): string | undefined {
  const list = (v: any): any[] => (Array.isArray(v) ? v : v == null ? [] : [v])
  for (const ext of list(blipNode?.['a:extLst']?.['a:ext']))
    for (const layer of list(ext?.['a14:imgProps']?.['a14:imgLayer']))
      if (layer?.['@_r:embed']) return String(layer['@_r:embed'])
  return undefined
}

function imgPropsBrightnessContrast(blipNode: any): unknown {
  const list = (v: any): any[] => (Array.isArray(v) ? v : v == null ? [] : [v])
  for (const ext of list(blipNode?.['a:extLst']?.['a:ext']))
    for (const layer of list(ext?.['a14:imgProps']?.['a14:imgLayer']))
      for (const effect of list(layer?.['a14:imgEffect'])) {
        const found = list(effect?.['a14:brightnessContrast'])[0]
        if (found !== undefined) return found
      }
  return undefined
}

/** <a:biLevel thresh>: black/white threshold in 1/1000 %, default 50%. */
function parseBiLevel(blipNode: any): number | undefined {
  const bl = blipNode?.['a:biLevel']
  if (bl === undefined) return undefined
  // A bare self-closing <a:biLevel/> parses to '' and keeps the 50% default
  const thresh = bl && typeof bl === 'object' ? intOr(bl['@_thresh'], 50000) : 50000
  return Math.max(0, Math.min(1, thresh / 100000))
}

/** <a:duotone>: two colors mapping image luminance dark→light (theme texture backgrounds). */
function parseDuotone(blipNode: any, ctx: ParseContext): [string, string] | undefined {
  const duoRaw = blipNode?.['a:duotone']
  // <a:grayscl/>: luminance-only rendering — exactly a black→white duotone ramp
  if (!duoRaw) return blipNode?.['a:grayscl'] !== undefined ? ['#000000', '#FFFFFF'] : undefined
  const clrs: Array<{ c: string; tag: string }> = []
  for (const tag of ['a:schemeClr', 'a:srgbClr', 'a:prstClr', 'a:sysClr']) {
    const raw = duoRaw[tag]
    const arr: any[] = Array.isArray(raw) ? raw : raw ? [raw] : []
    for (const c of arr) {
      const resolved = resolveColorNode({ [tag]: c }, ctx)
      if (resolved) clrs.push({ c: resolved, tag })
    }
  }
  if (clrs.length < 2) return undefined
  let pair = clrs.slice(0, 2)
  // The parser keeps order within one tag type but loses it across types, and
  // Office's standard picture duotone mixes types (<a:prstClr black/> +
  // <a:schemeClr accent/>): restore dark-to-light by luminance in that case
  if (pair[0]!.tag !== pair[1]!.tag) {
    const lum = (h: string) =>
      0.299 * parseInt(h.slice(1, 3), 16) +
      0.587 * parseInt(h.slice(3, 5), 16) +
      0.114 * parseInt(h.slice(5, 7), 16)
    pair = [...pair].sort((a, b) => lum(a.c) - lum(b.c))
  }
  return [pair[0]!.c, pair[1]!.c]
}

/** <a:clrChange>: replace clrFrom pixels with clrTo (alpha 0 clrTo = color-to-transparent, common on metafiles). */
function parseClrChange(
  blipNode: any,
  ctx: ParseContext,
): { from: string; to: string } | undefined {
  const cc = blipNode?.['a:clrChange']
  if (!cc) return undefined
  const from = resolveColorNode(cc['a:clrFrom'], ctx)
  const to = resolveColorNode(cc['a:clrTo'], ctx)
  return from && to ? { from, to } : undefined
}

function parseFill(spPr: any, ctx: ParseContext): Fill | undefined {
  if (!spPr) return undefined
  if ('a:noFill' in spPr) return { type: 'none' }
  // <a:grpFill/>: inherit the enclosing group's grpSpPr fill
  if ('a:grpFill' in spPr) return ctx.groupFill

  const solid = spPr['a:solidFill']
  if (solid) {
    const color = resolveColorNode(solid, ctx)
    if (color) return { type: 'solid', color }
  }

  const grad = spPr['a:gradFill']
  if (grad) return parseGradFill(grad, ctx)

  const blip = spPr['a:blipFill']
  if (blip) {
    const embedId = blipEmbedId(blip['a:blip'])
    const mediaRef = blipMediaRef(blip['a:blip'], embedId, ctx)
    if (mediaRef) {
      const alphaAmt = blip['a:blip']?.['a:alphaModFix']?.['@_amt']
      const alpha =
        alphaAmt != null ? Math.max(0, Math.min(1, parseInt(alphaAmt, 10) / 100000)) : undefined
      const duotone = parseDuotone(blip['a:blip'], ctx)
      const clrChange = parseClrChange(blip['a:blip'], ctx)
      const lum = parseLum(blip['a:blip'])
      const biLevel = parseBiLevel(blip['a:blip'])
      const fr = blip['a:stretch']?.['a:fillRect']
      const pct = (v: unknown) => (v != null ? (parseInt(String(v), 10) || 0) / 100000 : 0)
      const fillRect =
        fr && (fr['@_l'] != null || fr['@_t'] != null || fr['@_r'] != null || fr['@_b'] != null)
          ? { l: pct(fr['@_l']), t: pct(fr['@_t']), r: pct(fr['@_r']), b: pct(fr['@_b']) }
          : undefined
      const tl = blip['a:tile']
      // A bare self-closing <a:tile/> parses to '' — it still tiles with all defaults
      const tlAttrs = tl && typeof tl === 'object' ? tl : {}
      const tile =
        tl !== undefined
          ? {
              tx: intOr(tlAttrs['@_tx'], 0),
              ty: intOr(tlAttrs['@_ty'], 0),
              sx: intOr(tlAttrs['@_sx'], 100000) / 100000,
              sy: intOr(tlAttrs['@_sy'], 100000) / 100000,
              algn: String(tlAttrs['@_algn'] ?? 'tl'),
            }
          : undefined
      return {
        type: 'image',
        mediaRef,
        mode: 'a:tile' in blip ? 'tile' : 'stretch',
        ...(alpha != null && alpha < 1 ? { alpha } : {}),
        ...(fillRect ? { fillRect } : {}),
        ...(duotone ? { duotone } : {}),
        ...(clrChange ? { clrChange } : {}),
        ...(lum ? { lum } : {}),
        ...(biLevel != null ? { biLevel } : {}),
        ...(tile ? { tile } : {}),
      }
    }
  }

  const pat = spPr['a:pattFill']
  if (pat) {
    const fg = resolveColorNode(pat['a:fgClr'], ctx) ?? '#000000'
    const bg = resolveColorNode(pat['a:bgClr'], ctx) ?? '#FFFFFF'
    return { type: 'pattern', fg, bg, preset: String(pat['@_prst'] ?? 'pct50') }
  }

  return undefined
}

/** Parse a gradient fill <a:gradFill>. */
function parseGradFill(grad: any, ctx: ParseContext): Fill | undefined {
  const gsLst = grad['a:gsLst']?.['a:gs']
  const list = gsLst ? (Array.isArray(gsLst) ? gsLst : [gsLst]) : []
  const stops = list
    .map((gs: any) => {
      const pos = percentFraction(gs['@_pos']) ?? 0 // 0..100000 → 0..1
      const color = resolveColorNode(gs, ctx)
      return color ? { pos, color } : null
    })
    .filter((s: any): s is { pos: number; color: string } => !!s)
  if (!stops.length) return undefined
  // Linear gradient angle: <a:lin ang=""> (unit 1/60000 degree). A gradFill with neither
  // a:lin nor a:path renders top→bottom in PowerPoint (tdf104788 measured), not the spec's 0°
  const lin = grad['a:lin']
  const pathType = grad['a:path']?.['@_path']
  // An explicit a:lin without ang keeps the schema default 0; only a fully
  // directionless gradFill gets the measured vertical default
  const angle =
    lin != null ? parseInt(lin['@_ang'], 10) || 0 : grad['a:path'] == null ? 5400000 : undefined
  const scaled = lin != null && (lin['@_scaled'] === '1' || lin['@_scaled'] === 'true')
  const ftr = grad['a:path']?.['a:fillToRect']
  // Omitted fillToRect attributes default to 0 (whole tile rect), not to a centered inset.
  const frac = (v: unknown) => percentFraction(v) ?? 0
  const tr = grad['a:tileRect']
  const tileRect =
    tr != null && typeof tr === 'object'
      ? { l: frac(tr['@_l']), t: frac(tr['@_t']), r: frac(tr['@_r']), b: frac(tr['@_b']) }
      : undefined
  return {
    type: 'gradient',
    stops,
    ...(angle != null ? { angle } : {}),
    ...(scaled ? { scaled: true } : {}),
    ...(pathType === 'circle' || pathType === 'rect' || pathType === 'shape'
      ? { path: pathType }
      : {}),
    ...(ftr
      ? {
          fillTo: {
            l: frac(ftr['@_l']),
            t: frac(ftr['@_t']),
            r: frac(ftr['@_r']),
            b: frac(ftr['@_b']),
          },
        }
      : {}),
    ...(tileRect && (tileRect.l || tileRect.t || tileRect.r || tileRect.b) ? { tileRect } : {}),
  }
}

/** Color resolution lives in color.ts (shared with placeholder style inheritance); this is a thin wrapper taking ctx.theme. */
function resolveColorNode(node: any, ctx: ParseContext): string | undefined {
  return resolveColorNodeShared(node, ctx.theme, ctx.phClr)
}

const COLOR_NODE_TAGS = [
  'a:srgbClr',
  'a:schemeClr',
  'a:sysClr',
  'a:prstClr',
  'a:hslClr',
  'a:scrgbClr',
]

const xmlAttrEsc = (v: string): string =>
  v.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')

/** Re-serialize a parsed color node (tag + attrs + flat modifier children like tint/lumMod)
 * so the rebuild path can restore it verbatim instead of baking in the resolved value. */
/** colorNodeXml, but only for non-plain colors (schemeClr/prstClr/srgbClr+mods): a bare
 *  srgbClr already round-trips through the baked path, so it need not be stored. */
function nonPlainColorNode(container: any): string | undefined {
  if (container == null) return undefined
  const srgb = container['a:srgbClr']
  const srgbPlain =
    srgb != null && typeof srgb === 'object' && !Object.keys(srgb).some((k) => k.startsWith('a:'))
  if (srgbPlain) return undefined
  return colorNodeXml(container)
}

function colorNodeXml(fillNode: any): string | undefined {
  for (const tag of COLOR_NODE_TAGS) {
    const n = fillNode?.[tag]
    if (n == null) continue
    const node = typeof n === 'object' ? n : {}
    const attrs = Object.keys(node)
      .filter((k) => k.startsWith('@_'))
      .map((k) => ` ${k.slice(2)}="${xmlAttrEsc(String(node[k]))}"`)
      .join('')
    const kids = Object.keys(node)
      .filter((k) => k.startsWith('a:'))
      .map((k) => {
        const arr = Array.isArray(node[k]) ? node[k] : [node[k]]
        return arr
          .map((c: any) => {
            const cAttrs = Object.keys(c ?? {})
              .filter((x) => x.startsWith('@_'))
              .map((x) => ` ${x.slice(2)}="${xmlAttrEsc(String(c[x]))}"`)
              .join('')
            return `<${k}${cAttrs}/>`
          })
          .join('')
      })
      .join('')
    return kids ? `<${tag}${attrs}>${kids}</${tag}>` : `<${tag}${attrs}/>`
  }
  return undefined
}

// ── Text ─────────────────────────────────────────────────────────────

function parseTextBody(
  txBody: any,
  ctx: ParseContext,
  phChain: TextStyleLevels[] = [],
  // Per-attribute bodyPr inset inheritance from the placeholder chain (layout over master);
  // only attrs absent on this bodyPr fall through to it (then to the spec defaults)
  inheritedInsets?: { l?: number; t?: number; r?: number; b?: number },
): TextBody {
  const bodyPrRaw = txBody['a:bodyPr']
  const bodyPr = bodyPrRaw && typeof bodyPrRaw === 'object' ? bodyPrRaw : {}
  const anchorMap: Record<string, TextBody['anchor']> = { t: 'top', ctr: 'middle', b: 'bottom' }
  const paras = txBody['a:p']
    ? Array.isArray(txBody['a:p'])
      ? txBody['a:p']
      : [txBody['a:p']]
    : []
  // Inheritance chain: the shape's own <a:lstStyle> first, then the placeholder layout/master chain
  const ownStyle = parseLstStyleLevels(txBody['a:lstStyle'], ctx.theme, {
    mediaRels: ctx.mediaRels,
  })
  const chain: Array<TextStyleLevels | undefined> = [
    ownStyle ? { ...ownStyle, src: 'shape lstStyle' } : undefined,
    ...phChain,
  ]
  const paragraphs: Paragraph[] = paras.map((p: any) => parseParagraph(p, ctx, chain))

  let autofit: TextBody['autofit'] = 'none'
  if ('a:normAutofit' in bodyPr) autofit = 'shrink'
  else if ('a:spAutoFit' in bodyPr) autofit = 'resize'
  // Font-shrink/line-spacing-reduction ratios precomputed by PowerPoint (1/1000 %):
  // used directly for rendering; otherwise files with shrunk text would display too large per our own metrics
  const naf = bodyPr['a:normAutofit']
  const nafAttr = (k: string): number | undefined => {
    const v = naf && typeof naf === 'object' ? naf[k] : undefined
    const ratio = percentFraction(v)
    return ratio != null && ratio > 0 ? ratio : undefined
  }
  const fontScale = nafAttr('@_fontScale')
  const lnSpcReduction = nafAttr('@_lnSpcReduction')
  const vertRaw = bodyPr['@_vert']
  const vert: TextBody['vert'] =
    vertRaw === 'eaVert' || vertRaw === 'vert' || vertRaw === 'vert270' || vertRaw === 'wordArtVert'
      ? vertRaw
      : undefined

  // WordArt text extrusion: bodyPr-level sp3d depth + camera tilt decide the offset direction
  let extrusion3d: TextBody['extrusion3d']
  const bodySp3d = bodyPr['a:sp3d']
  const depthEmu = bodySp3d ? intOr(bodySp3d['@_extrusionH'], 0) : 0
  if (depthEmu > 0) {
    const extClr = bodySp3d['a:extrusionClr']
    const color =
      (extClr && typeof extClr === 'object' ? resolveColorNode(extClr, ctx) : undefined) ??
      '#808080'
    const rot = bodyPr['a:scene3d']?.['a:camera']?.['a:rot']
    extrusion3d = {
      color,
      depthEmu,
      latDeg: intOr(rot?.['@_lat'], 0) / 60000,
      lonDeg: intOr(rot?.['@_lon'], 0) / 60000,
    }
  }

  const bodyScene3d = parseScene3D(bodyPr, ctx)

  // WordArt preset text warp (<a:prstTxWarp prst avLst>)
  let txWarp: TextBody['txWarp']
  const warpNode = bodyPr['a:prstTxWarp']
  if (warpNode && typeof warpNode === 'object' && warpNode['@_prst']) {
    const prst = String(warpNode['@_prst'])
    if (prst !== 'textNoShape') {
      const adj: Record<string, number> = {}
      const gds = warpNode['a:avLst']?.['a:gd']
      for (const gd of Array.isArray(gds) ? gds : gds ? [gds] : []) {
        const m = /^val (-?\d+)$/.exec(String(gd['@_fmla'] ?? ''))
        if (gd['@_name'] && m) adj[String(gd['@_name'])] = parseInt(m[1]!, 10)
      }
      txWarp = { prst, ...(Object.keys(adj).length ? { adj } : {}) }
    }
  }

  return {
    paragraphs,
    anchor: bodyPr['@_anchor'] ? anchorMap[bodyPr['@_anchor']] : undefined,
    ...(bodyPr['@_anchorCtr'] != null
      ? { anchorCtr: String(bodyPr['@_anchorCtr']) === '1' || bodyPr['@_anchorCtr'] === 'true' }
      : {}),
    insets: {
      l: intOr(bodyPr['@_lIns'], inheritedInsets?.l ?? DEFAULT_BODY_INSETS.l),
      t: intOr(bodyPr['@_tIns'], inheritedInsets?.t ?? DEFAULT_BODY_INSETS.t),
      r: intOr(bodyPr['@_rIns'], inheritedInsets?.r ?? DEFAULT_BODY_INSETS.r),
      b: intOr(bodyPr['@_bIns'], inheritedInsets?.b ?? DEFAULT_BODY_INSETS.b),
    },
    autofit,
    ...(fontScale != null ? { fontScale } : {}),
    ...(lnSpcReduction != null ? { lnSpcReduction } : {}),
    wrap: bodyPr['@_wrap'] !== 'none',
    ...(vert ? { vert } : {}),
    ...(intOr(bodyPr['@_numCol'], 1) > 1
      ? { numCol: intOr(bodyPr['@_numCol'], 1), spcCol: intOr(bodyPr['@_spcCol'], 0) }
      : {}),
    ...(extrusion3d ? { extrusion3d } : {}),
    ...(bodyScene3d ? { scene3d: bodyScene3d } : {}),
    ...(txWarp ? { txWarp } : {}),
  }
}

/** <a:spcPct val="150000"/> or val="150%" → 150 (%). */
function spcPct(node: any): number | undefined {
  return percentPoints(node?.['a:spcPct']?.['@_val'])
}

/** <a:spcPts val="2400"/> → 24 (pt). */
function spcPts(node: any): number | undefined {
  const v = node?.['a:spcPts']?.['@_val']
  return v != null ? (parseInt(v, 10) || 0) / 100 : undefined
}

function parseParagraph(
  p: any,
  ctx: ParseContext,
  chain: Array<TextStyleLevels | undefined> = [],
): Paragraph {
  // Some generators repeat <a:pPr> after the runs; the first one is the one the save path patches
  const pPrNode = p['a:pPr']
  const pPr = (Array.isArray(pPrNode) ? pPrNode[0] : pPrNode) ?? {}
  const alignMap: Record<string, Paragraph['align']> = {
    l: 'left',
    ctr: 'center',
    r: 'right',
    just: 'justify',
  }
  const parsedLevel = pPr['@_lvl'] ? parseInt(pPr['@_lvl'], 10) : undefined
  const level =
    parsedLevel != null && Number.isFinite(parsedLevel)
      ? Math.max(0, Math.min(8, parsedLevel))
      : undefined
  // Inherited default style for this level (shape lstStyle → layout ph → master ph → master txStyles)
  const dflt = mergeTextStyleChain(chain, level ?? 0)
  // The paragraph's own <a:pPr><a:defRPr> sits between the runs and that chain:
  // PowerPoint resolves run rPr → paragraph defRPr → inherited level style, so a run
  // without sz/b/fill takes them from here (python-pptx paragraph.font, WPS exports).
  const defRPrNode = pPr['a:defRPr']
  const paraStyle = parseDefRPrStyle(defRPrNode, ctx.theme, ctx.phClr)
  const runDflt = paraStyle
    ? { ...dflt, ...paraStyle, src: paragraphSources(dflt, paraStyle) }
    : dflt
  // A paragraph defRPr naming a concrete ea face replaces the level's theme ref, not just its resolution
  if (runDflt && paraStyle?.eaFont && !paraStyle.eaFontRef) delete runDflt.eaFontRef
  if (runDflt && paraStyle?.latinFont && !paraStyle.latinFontRef) delete runDflt.latinFontRef
  if (runDflt && paraStyle?.csFont && !paraStyle.csFontRef) delete runDflt.csFontRef
  const defRPr = paraStyle ? parseParagraphDefRPr(defRPrNode, paraStyle) : undefined
  const runsRaw = p['a:r'] ? (Array.isArray(p['a:r']) ? p['a:r'] : [p['a:r']]) : []
  const runs: TextRun[] = runsRaw.map((r: any) => {
    const run = parseRun(r, ctx, runDflt)
    // a:fld rewritten to a:r by parseShapeFragment (a genuine a:r never carries @_type)
    if (r?.['@_type']) {
      run.field = String(r['@_type'])
      if (r['@_id']) run.fieldId = String(r['@_id'])
    }
    if (r?.['@_gxRaw']) run.rawXml = base64ToUtf8(String(r['@_gxRaw']))
    return run
  })
  // <a:fld> reaching here in its original form (parse paths without the fragment
  // rewrite, e.g. master footers): order relative to a:r is lost, appending is the
  // legacy fallback — a footer fld usually owns its paragraph.
  const fldsRaw = p['a:fld'] ? (Array.isArray(p['a:fld']) ? p['a:fld'] : [p['a:fld']]) : []
  for (const f of fldsRaw) {
    const run = parseRun(f, ctx, runDflt)
    if (f?.['@_type']) {
      run.field = String(f['@_type'])
      if (f['@_id']) run.fieldId = String(f['@_id'])
    }
    runs.push(run)
  }

  // Empty paragraph: line height comes from <a:endParaRPr> (the paragraph mark) and
  // overrides even an empty run's own rPr (probe-measured; Google Slides exports lean
  // on this with 80pt marks between text blocks). Parsed as a textless marker run.
  // A field with no cached text (<a:fld type="slidenum"> straight from the layout,
  // never opened in PowerPoint) is not empty: its value is substituted at render time.
  const endPr = p['a:endParaRPr']
  if (endPr && typeof endPr === 'object' && runs.every((r) => !r.text && !r.field && !r.rawXml)) {
    const mark = parseRun({ 'a:rPr': endPr, 'a:t': '' }, ctx, runDflt)
    mark.paraMark = true
    runs.splice(0, runs.length, mark)
  }

  // Line spacing: spcPct (%) or spcPts (absolute pt); space before/after: spcPts / spcPct (as % of single line height).
  // An explicit node overrides wholesale; otherwise inherited from the lstStyle/placeholder/master txStyles chain
  const lnSpcNode = pPr['a:lnSpc']
  const lineHeight = lnSpcNode ? spcPct(lnSpcNode) : dflt?.lineHeight
  const lineExact = lnSpcNode ? spcPts(lnSpcNode) : dflt?.lineExact
  const befNode = pPr['a:spcBef']
  const spaceBefore = befNode ? spcPts(befNode) : dflt?.spaceBefore
  const spaceBeforePct = befNode ? spcPct(befNode) : dflt?.spaceBeforePct
  const aftNode = pPr['a:spcAft']
  const spaceAfter = aftNode ? spcPts(aftNode) : dflt?.spaceAfter
  const spaceAfterPct = aftNode ? spcPct(aftNode) : dflt?.spaceAfterPct

  // Bullets: buNone / buChar / buAutoNum (color from buClr, defaults to the run text color)
  let bullet: Paragraph['bullet']
  if (pPr['a:buNone'] !== undefined) bullet = { type: 'none' }
  else if (pPr['a:buChar']?.['@_char'] != null) {
    bullet = { type: 'char', char: decodeNumericCharRefs(String(pPr['a:buChar']['@_char'])) }
  } else if (pPr['a:buAutoNum']) {
    bullet = { type: 'number' }
    if (pPr['a:buAutoNum']['@_type']) bullet.numType = String(pPr['a:buAutoNum']['@_type'])
    const startAt = parseInt(pPr['a:buAutoNum']['@_startAt'], 10)
    if (Number.isFinite(startAt) && startAt > 1)
      bullet.startAt = Math.min(startAt, MAX_AUTO_NUM_START)
  } else if (pPr['a:buBlip'] !== undefined) {
    bullet = { type: 'blip' }
    const embed = blipEmbedId(pPr['a:buBlip']?.['a:blip'])
    if (embed) {
      bullet.blipEmbedId = embed
      const ref = ctx.mediaRels?.get(embed)
      if (ref) bullet.mediaRef = ref
    }
  }
  if (bullet && bullet.type !== 'none') {
    if (pPr['a:buClr']) {
      const c = resolveColorNode(pPr['a:buClr'], ctx)
      if (c) bullet.color = c
      const node = nonPlainColorNode(pPr['a:buClr'])
      if (node) bullet.colorNodeXml = node
    }
    if (pPr['a:buFont']?.['@_typeface']) bullet.font = String(pPr['a:buFont']['@_typeface'])
    if (pPr['a:buSzPct']?.['@_val']) {
      const v = parseInt(pPr['a:buSzPct']['@_val'], 10)
      if (Number.isFinite(v)) bullet.sizePct = v / 1000
    }
    if (pPr['a:buSzPts']?.['@_val']) {
      const v = parseInt(pPr['a:buSzPts']['@_val'], 10)
      if (Number.isFinite(v)) bullet.sizePt = v / 100
    }
  }

  const marLRaw = pPr['@_marL'] != null ? parseInt(pPr['@_marL'], 10) : undefined
  const marRRaw = pPr['@_marR'] != null ? parseInt(pPr['@_marR'], 10) : undefined
  const indentRaw = pPr['@_indent'] != null ? parseInt(pPr['@_indent'], 10) : undefined
  const defTabSzRaw = pPr['@_defTabSz'] != null ? parseInt(pPr['@_defTabSz'], 10) : undefined
  const tabNodes = pPr['a:tabLst']?.['a:tab']
  const tabStops = (Array.isArray(tabNodes) ? tabNodes : tabNodes ? [tabNodes] : [])
    .map((t: any) => ({
      pos: parseInt(t['@_pos'], 10),
      ...(t['@_algn'] ? { algn: String(t['@_algn']) } : {}),
    }))
    .filter((t: { pos: number }) => Number.isFinite(t.pos))
    .sort((a: { pos: number }, b: { pos: number }) => a.pos - b.pos)
  // Inheritance fallback: explicit pPr wins, level defaults from the placeholder/lstStyle chain fill gaps
  // (the master bodyStyle's buChar/marL/indent is where classic-template body bullets come from).
  // No field-wise merge: a paragraph redefining its bullet resets unspecified buClr/buSzPct/buFont
  // to follow the text (buClrTx/buSzTx/buFontTx semantics), not the chain's values.
  let effBullet = bullet ?? dflt?.bullet
  // buFontTx/buSzTx/buClrTx on a paragraph that inherits its glyph: the glyph stays, but
  // font/size/color follow the text instead of the chain's values
  if (!bullet && effBullet && effBullet.type !== 'none') {
    const tx = (k: string) => pPr[k] !== undefined
    if (tx('a:buFontTx') || tx('a:buSzTx') || tx('a:buClrTx')) {
      effBullet = { ...effBullet }
      if (tx('a:buFontTx')) delete effBullet.font
      if (tx('a:buSzTx')) {
        delete effBullet.sizePct
        delete effBullet.sizePt
      }
      if (tx('a:buClrTx')) delete effBullet.color
    }
  }
  const hasMarL = marLRaw != null && !Number.isNaN(marLRaw)
  const hasMarR = marRRaw != null && !Number.isNaN(marRRaw)
  const hasIndent = indentRaw != null && !Number.isNaN(indentRaw)
  const hasDefTabSz = defTabSzRaw != null && !Number.isNaN(defTabSzRaw)
  const marL = hasMarL ? marLRaw : dflt?.marL
  const indent = hasIndent ? indentRaw : dflt?.indent

  // rtl attribute: "1"/"true" and "0"/"false" are both explicit (an explicit LTR base
  // overrides first-strong-character inference in layout); absent stays undefined
  const rtlAttr = pPr['@_rtl']
  const rtl =
    rtlAttr === '1' || rtlAttr === 'true'
      ? true
      : rtlAttr === '0' || rtlAttr === 'false'
        ? false
        : undefined
  // Line-break switches inherit through lstStyle/master txStyles like any level property
  const brkFlag = (k: 'hangingPunct' | 'latinLnBrk' | 'eaLnBrk'): boolean | undefined => {
    const v = pPr[`@_${k}`]
    if (v === '1' || v === 'true') return true
    if (v === '0' || v === 'false') return false
    return dflt?.[k]
  }
  const hangingPunct = brkFlag('hangingPunct')
  const latinLnBrk = brkFlag('latinLnBrk')
  const eaLnBrk = brkFlag('eaLnBrk')

  // Record which properties come from an explicit pPr (the rebuild path writes only explicit items; inherited values are not baked in)
  const pPrExplicit: NonNullable<Paragraph['pPrExplicit']> = {
    ...(pPr['@_algn'] ? { align: true } : {}),
    ...(lnSpcNode ? { lnSpc: true } : {}),
    ...(befNode ? { spcBef: true } : {}),
    ...(aftNode ? { spcAft: true } : {}),
    ...(bullet ? { bullet: true } : {}),
    ...(hasMarL ? { marL: true } : {}),
    ...(hasMarR ? { marR: true } : {}),
    ...(hasIndent ? { indent: true } : {}),
    ...(tabStops.length ? { tabLst: true } : {}),
    ...(hasDefTabSz ? { defTabSz: true } : {}),
    ...(pPr['@_hangingPunct'] != null ? { hangingPunct: true } : {}),
    ...(pPr['@_latinLnBrk'] != null ? { latinLnBrk: true } : {}),
    ...(pPr['@_eaLnBrk'] != null ? { eaLnBrk: true } : {}),
  }

  return {
    runs,
    align: pPr['@_algn'] ? alignMap[pPr['@_algn']] : dflt?.align,
    ...(pPr['@_algn'] || dflt?.align != null
      ? { alignSrc: pPr['@_algn'] ? 'paragraph' : (dflt?.src?.align ?? 'inherited') }
      : {}),
    ...(rtl != null ? { rtl } : {}),
    ...(hangingPunct != null ? { hangingPunct } : {}),
    ...(latinLnBrk != null ? { latinLnBrk } : {}),
    ...(eaLnBrk != null ? { eaLnBrk } : {}),
    level,
    pPrExplicit,
    ...(lineHeight != null ? { lineHeight } : {}),
    ...(lineExact != null ? { lineExact } : {}),
    ...(spaceBefore != null ? { spaceBefore } : {}),
    ...(spaceAfter != null ? { spaceAfter } : {}),
    ...(spaceBeforePct != null ? { spaceBeforePct } : {}),
    ...(spaceAfterPct != null ? { spaceAfterPct } : {}),
    ...(effBullet ? { bullet: effBullet } : {}),
    ...(marL != null ? { marL } : {}),
    ...(hasMarR ? { marR: marRRaw } : {}),
    ...(indent != null ? { indent } : {}),
    ...(tabStops.length ? { tabStops } : {}),
    ...(hasDefTabSz ? { defTabSz: defTabSzRaw } : {}),
    ...(defRPr ? { defRPr } : {}),
  }
}

/**
 * Model form of a paragraph's <a:pPr><a:defRPr> for write-back: the resolved display
 * values (size/bold/italic/cap/color) plus the raw typeface attributes so theme font
 * references (+mn-lt …) survive a rebuild.
 */
function parseParagraphDefRPr(defRPrNode: any, style: LevelTextStyle): ParagraphDefaultRunProps {
  const typeface = (slot: string): string | undefined => {
    const v = defRPrNode?.[slot]?.['@_typeface']
    return v != null && v !== '' ? String(v) : undefined
  }
  const latinFont = typeface('a:latin')
  const eaFont = typeface('a:ea')
  const csFont = typeface('a:cs')
  const colorNode = nonPlainColorNode(defRPrNode?.['a:solidFill'])
  return {
    ...(style.fontSize != null ? { fontSize: style.fontSize } : {}),
    ...(style.bold != null ? { bold: style.bold } : {}),
    ...(style.italic != null ? { italic: style.italic } : {}),
    ...(style.cap != null ? { cap: style.cap } : {}),
    ...(style.letterSpacing != null ? { letterSpacing: style.letterSpacing } : {}),
    ...(style.color != null ? { color: style.color } : {}),
    ...(colorNode ? { colorNodeXml: colorNode } : {}),
    ...(latinFont ? { latinFont } : {}),
    ...(eaFont ? { eaFont } : {}),
    ...(csFont ? { csFont } : {}),
  }
}

// East Asian (OOXML a:ea bucket): Chinese/Japanese + Hangul (jamo/syllables), matching the EAW fullwidth ranges in metrics
export const CJK_RE =
  /[\u1100-\u11ff\u2e80-\u303e\u3041-\u33ff\u3400-\u9fff\ua960-\ua97f\uac00-\ud7a3\uf900-\ufaff\ufe30-\ufe4f\uff00-\uffef]/
// Complex Script (OOXML a:cs bucket): Hebrew/Arabic/Indic/Thai/Lao/Myanmar/Khmer + presentation forms
const CS_RE =
  /[\u0590-\u07bf\u08a0-\u08ff\u0900-\u0dff\u0e00-\u0eff\u1000-\u109f\u1780-\u17ff\ufb1d-\ufdff\ufe70-\ufeff]/

const SOURCE_FIELDS = [
  'fontSize',
  'bold',
  'italic',
  'color',
  'latinFont',
  'eaFont',
  'csFont',
  'align',
] as const

/** The paragraph's own defRPr overrides the chain for the fields it sets. */
function paragraphSources(
  dflt: LevelTextStyle | undefined,
  paraStyle: LevelTextStyle,
): NonNullable<LevelTextStyle['src']> {
  const src: NonNullable<LevelTextStyle['src']> = { ...dflt?.src }
  for (const field of SOURCE_FIELDS) {
    if (paraStyle[field] != null) src[field] = 'paragraph defRPr'
  }
  return src
}

function themeFontSource(ref: string | undefined): string | undefined {
  if (!ref?.startsWith('+')) return undefined
  return ref.startsWith('+mj') ? 'theme major' : 'theme minor'
}

function parseRun(r: any, ctx: ParseContext, dflt?: LevelTextStyle): TextRun {
  const rPr = r['a:rPr'] ?? {}
  const redactLabel = readRedactLabel(rPr)
  const rawT = r['a:t']
  const text = decodeNumericCharRefs(
    typeof rawT === 'string'
      ? rawT
      : rawT == null
        ? ''
        : typeof rawT === 'object'
          ? String(rawT['#text'] ?? '')
          : String(rawT),
  )
  const hlink = rPr['a:hlinkClick']
  const hlinkNamedAction = namedActionOf(hlink?.['@_action'] ? String(hlink['@_action']) : null)
  const hlinkTarget = hlinkNamedAction
    ? `action:${hlinkNamedAction}`
    : hlink?.['@_r:id']
      ? ctx.hlinkRels?.get(String(hlink['@_r:id']))
      : undefined
  const fill = rPr['a:solidFill']
  // WordArt gradient text fill: resolved stops for display, mid-stop as the flat fallback color
  let gradient: TextRun['gradient']
  if (rPr['a:gradFill'] && typeof rPr['a:gradFill'] === 'object') {
    const g = parseFill(rPr, ctx)
    if (g?.type === 'gradient' && g.stops.length) {
      gradient = {
        stops: g.stops,
        ...(g.angle != null ? { angle: g.angle } : {}),
        ...(g.scaled ? { scaled: true } : {}),
      }
    }
  }
  // PowerPoint styles linked runs with the theme hlink color unless the run has an explicit fill
  const color =
    (fill ? resolveColorNode(fill, ctx) : undefined) ??
    gradient?.stops[Math.floor(gradient.stops.length / 2)]?.color ??
    (hlinkTarget ? ctx.theme?.colors?.hlink : undefined) ??
    dflt?.color
  // Whether the color is display-only: from schemeClr/inheritance (not an explicit run srgbClr).
  // The patch path uses this to avoid baking theme colors into srgbClr (theme switches must stay linked).
  // An srgbClr carrying transform children (lumMod/lumOff/alpha…) resolves to a computed display
  // value too: rewriting would bake the computation in and drop the modifiers, so it gets the same
  // keep-bytes-unless-changed treatment.
  const srgb = fill?.['a:srgbClr']
  const srgbHasMods =
    srgb != null && typeof srgb === 'object' && Object.keys(srgb).some((k) => k.startsWith('a:'))
  const colorFollowsTheme = color != null && (!(fill && srgb) || srgbHasMods)
  const colorInherited = color != null && !fill
  // Text highlight <a:highlight> (PowerPoint draws it as a background behind the run)
  const highlightNode = rPr['a:highlight']
  const highlight = highlightNode ? resolveColorNode(highlightNode, ctx) : undefined
  const langScript = eaScriptOfLang
  const runLangScript = langScript(rPr['@_altLang']) ?? langScript(rPr['@_lang'])
  // Line-breaking rules follow the language tag alone (not the text's script): a run's own
  // lang/altLang overrides the inherited level default (an explicit en-US has no EA rules);
  // no tag anywhere leaves eaLang unset for the layout's default editing language
  const ownLang = rPr['@_altLang'] != null || rPr['@_lang'] != null
  const eaLang = ownLang ? (runLangScript ?? 'none') : dflt?.eaLang
  // An ea theme ref on a theme with an empty <a:ea/>: the run's East Asian language (altLang
  // first), else the text's own kana/hangul, else the placeholder level's lang, else — for
  // bare ideographs — the theme's single Han script, picks the fontScheme per-script entry
  const eaScript: EaScript | undefined =
    runLangScript ??
    (/[\u3040-\u30ff\u31f0-\u31ff]/.test(text)
      ? 'ja'
      : /[\uac00-\ud7af\u1100-\u11ff]/.test(text)
        ? 'ko'
        : undefined) ??
    dflt?.eaScript ??
    (/[\u3400-\u9fff\uf900-\ufaff]/.test(text) ? 'han' : undefined)
  // Font: run explicit (incl. +mj/+mn theme refs) → inherited default → theme font
  const latin =
    resolveFontRef(rPr['a:latin']?.['@_typeface'], ctx.theme, eaScript) ?? dflt?.latinFont
  // An inherited ea theme ref was resolved without this run's script; redo it with the script
  const ea =
    resolveFontRef(rPr['a:ea']?.['@_typeface'] ?? dflt?.eaFontRef, ctx.theme, eaScript) ??
    dflt?.eaFont
  const cs =
    resolveFontRef(
      rPr['a:cs']?.['@_typeface'] ?? dflt?.csFontRef,
      ctx.theme,
      eaScript,
      csScriptOfText(text),
    ) ?? dflt?.csFont
  const sym = resolveFontRef(rPr['a:sym']?.['@_typeface'], ctx.theme)
  // Symbol-slot characters (Wingdings dots/checkmarks stored as U+F0xx PUA) draw with a:sym,
  // not the latin font; applied when the run is entirely PUA (the common single-glyph case)
  const puaOnly =
    sym != null && /^[\uf000-\uf0ff]+$/.test(text.replace(/\s+/g, '')) && !!text.trim()
  // Substitution script hint (PowerPoint order): run altLang/lang CJK tag first,
  // then the @charset declared on the bucket the family came from (own rPr only)
  const CHARSET_SCRIPT: Record<number, 'ja' | 'ko' | 'sc' | 'tc'> = {
    128: 'ja', // SHIFTJIS
    129: 'ko', // HANGUL
    130: 'ko', // JOHAB
    134: 'sc', // GB2312
    136: 'tc', // CHINESEBIG5
  }
  const charsetOf = (bucket: string): ('ja' | 'ko' | 'sc' | 'tc') | undefined => {
    if (runLangScript) return runLangScript
    if (rPr[bucket]?.['@_typeface'] == null) return undefined
    const v = rPr[bucket]['@_charset']
    if (v == null) return undefined
    const n = parseInt(String(v), 10)
    return Number.isFinite(n) ? CHARSET_SCRIPT[n & 0xff] : undefined
  }
  // Pick the bucket by script: complex script → a:cs, CJK → a:ea, otherwise → a:latin; fall back through buckets when missing
  // Declared @charset alone (no lang): what PowerPoint consults for Latin text in a missing face
  const charsetAttrOf = (bucket: string): ('ja' | 'ko' | 'sc' | 'tc') | undefined => {
    const v = rPr[bucket]?.['@_charset']
    if (rPr[bucket]?.['@_typeface'] == null || v == null) return undefined
    const n = parseInt(String(v), 10)
    return Number.isFinite(n) ? CHARSET_SCRIPT[n & 0xff] : undefined
  }
  const csPair =
    cs != null ? { f: cs, cset: charsetOf('a:cs'), decl: charsetAttrOf('a:cs') } : undefined
  const eaPair =
    ea != null ? { f: ea, cset: charsetOf('a:ea'), decl: charsetAttrOf('a:ea') } : undefined
  const latinPair =
    latin != null
      ? { f: latin, cset: charsetOf('a:latin'), decl: charsetAttrOf('a:latin') }
      : undefined
  const picked = puaOnly
    ? sym != null
      ? { f: sym, cset: undefined, decl: undefined }
      : undefined
    : ((CS_RE.test(text)
        ? (csPair ?? latinPair ?? eaPair)
        : CJK_RE.test(text)
          ? (eaPair ?? latinPair)
          : (latinPair ?? eaPair)) ??
      (ctx.theme?.minorFont != null
        ? { f: ctx.theme.minorFont, cset: undefined, decl: undefined }
        : undefined))
  const fontFamily = picked?.f
  // Only ea-bucket runs record it: complex-script runs keep a:cs for everything non-wide
  const latinFamily =
    picked && picked === eaPair && latinPair && latinPair.f !== picked.f ? latinPair.f : undefined
  // The hint steers CJK-glyph substitution only: latin-text runs substitute as western
  // even when the run carries a CJK altLang (prod_043's "Rakuten Sans" ko-KR runs render
  // with a latin substitute in PPT, not Malgun)
  // Latin-only text: only an explicitly declared CJK charset on the picked bucket steers the
  // substitute (prod_029: LG스마트체 charset=129 → Malgun digits); lang alone does not
  const fontScriptHint = CJK_RE.test(text) ? picked?.cset : picked?.decl
  const bAttr = rPr['@_b']
  const iAttr = rPr['@_i']
  // Text outline <a:rPr><a:ln> (WordArt): only solid-color outlines are modeled, kept by the rebuild path
  let outline: TextRun['outline']
  const lnNode = rPr['a:ln']
  if (lnNode && typeof lnNode === 'object' && lnNode['a:solidFill']) {
    const lnColor = resolveColorNode(lnNode['a:solidFill'], ctx)
    if (lnColor) {
      const stated = lnNode['@_w'] != null
      const w = stated ? parseInt(lnNode['@_w'], 10) : 9525
      outline = {
        color: lnColor,
        widthEmu: Number.isFinite(w) ? w : 9525,
        ...(stated ? {} : { noWidth: true }),
      }
    }
  }
  const outlineInherited = !outline && lnNode == null && !!dflt?.outline
  if (outlineInherited) outline = { ...dflt!.outline! }
  const runShadow = parseShadow(rPr, ctx) ?? dflt?.shadow
  const runGlow = parseGlow(rPr, ctx)
  const reflection = rPr['a:effectLst']?.['a:reflection'] != null
  const uAttr = rPr['@_u']
  const strikeAttr = rPr['@_strike']
  const hasStrike = strikeAttr !== undefined && strikeAttr !== 'noStrike'
  const latinRaw = rPr['a:latin']?.['@_typeface']
  const eaRaw = rPr['a:ea']?.['@_typeface']
  const csRaw = rPr['a:cs']?.['@_typeface']
  // Linked runs underline by default (PowerPoint hlink styling) unless u is explicit
  const linkUnderline = hlinkTarget != null && uAttr === undefined
  const inherited = (field: keyof NonNullable<LevelTextStyle['src']>, has: boolean) =>
    has ? (dflt?.src?.[field] ?? 'inherited') : 'default'
  const fontSource = (): string => {
    if (picked === undefined) return 'default'
    if (puaOnly) return 'run'
    const slot =
      picked === csPair
        ? 'a:cs'
        : picked === eaPair
          ? 'a:ea'
          : picked === latinPair
            ? 'a:latin'
            : null
    if (slot === null) return 'theme minor'
    const own = rPr[slot]?.['@_typeface']
    if (own != null) return themeFontSource(String(own)) ?? 'run'
    const ref =
      slot === 'a:latin' ? dflt?.latinFontRef : slot === 'a:ea' ? dflt?.eaFontRef : dflt?.csFontRef
    const layer =
      slot === 'a:latin'
        ? dflt?.src?.latinFont
        : slot === 'a:ea'
          ? dflt?.src?.eaFont
          : dflt?.src?.csFont
    return [themeFontSource(ref), layer ?? 'inherited'].filter(Boolean).join(' via ')
  }
  // sz/spc are integer hundredths. `?? dflt` does not catch NaN, so one malformed
  // attribute used to put NaN into every downstream glyph size and line height.
  const ownFontSize = hundredthsOr(rPr['@_sz'], undefined)
  const ownLetterSpacing = hundredthsOr(rPr['@_spc'], undefined)
  const styleSrc: RunStyleSource = {
    fontSize: ownFontSize != null ? 'run' : inherited('fontSize', dflt?.fontSize != null),
    bold: bAttr != null ? 'run' : inherited('bold', dflt?.bold != null),
    italic: iAttr != null ? 'run' : inherited('italic', dflt?.italic != null),
    color:
      fill || gradient
        ? 'run'
        : hlinkTarget && ctx.theme?.colors?.hlink
          ? 'theme hlink'
          : inherited('color', dflt?.color != null),
    fontFamily: fontSource(),
  }
  return {
    text,
    styleSrc,
    bold: bAttr != null ? bAttr === '1' || bAttr === 'true' : !!dflt?.bold,
    ...(bAttr == null ? { boldImplicit: true } : {}),
    italic: iAttr != null ? iAttr === '1' || iAttr === 'true' : !!dflt?.italic,
    ...(iAttr == null ? { italicImplicit: true } : {}),
    ...(() => {
      const cap = rPr['@_cap'] != null ? String(rPr['@_cap']) : dflt?.cap
      return cap && cap !== 'none' ? { cap } : {}
    })(),
    ...(rPr['@_cap'] != null ? { capExplicit: String(rPr['@_cap']) } : {}),
    underline: (uAttr !== undefined && uAttr !== 'none') || linkUnderline,
    ...(uAttr !== undefined && uAttr !== 'none' ? { underlineStyle: String(uAttr) } : {}),
    ...(uAttr === 'none' ? { underlineExplicitNone: true } : {}),
    ...(() => {
      const uFill = rPr['a:uFill']?.['a:solidFill']
      const c = uFill ? resolveColorNode(uFill, ctx) : undefined
      return c ? { underlineColor: c } : {}
    })(),
    ...(linkUnderline ? { underlineImplicit: true } : {}),
    // "Withheld from the model": the label is read off our own extension in the
    // rPr, never off the text. The words stay; only the model's view changes.
    ...(redactLabel ? { redact: redactLabel } : {}),
    ...(hasStrike ? { strike: true, strikeStyle: String(strikeAttr) } : {}),
    ...(strikeAttr === 'noStrike' ? { strikeExplicitNone: true } : {}),
    ...(latinRaw ? { latinFont: String(latinRaw) } : {}),
    ...(eaRaw ? { eaFont: String(eaRaw) } : {}),
    ...(csRaw ? { csFont: String(csRaw) } : {}),
    ...(!latinRaw && !eaRaw ? { fontImplicit: true } : {}),
    fontSize: ownFontSize ?? dflt?.fontSize,
    ...(ownFontSize != null ? {} : { fontSizeImplicit: true }),
    ...(ownLetterSpacing != null
      ? { letterSpacing: ownLetterSpacing }
      : dflt?.letterSpacing
        ? { letterSpacingInherited: dflt.letterSpacing }
        : {}),
    ...(rPr['@_kern'] != null ? { kern: (parseInt(rPr['@_kern'], 10) || 0) / 100 } : {}),
    ...(rPr['@_baseline'] ? { baseline: percentPoints(rPr['@_baseline']) ?? 0 } : {}),
    fontFamily,
    ...(latinFamily ? { latinFamily } : {}),
    ...(fontScriptHint != null ? { fontScriptHint } : {}),
    ...(eaLang ? { eaLang } : {}),
    ...(rPr['@_lang'] != null ? { lang: String(rPr['@_lang']) } : {}),
    ...(rPr['@_altLang'] != null ? { altLang: String(rPr['@_altLang']) } : {}),
    ...(rPr['@_noProof'] != null
      ? { noProof: rPr['@_noProof'] === '1' || rPr['@_noProof'] === 'true' }
      : {}),
    color,
    ...(colorFollowsTheme ? { colorFollowsTheme } : {}),
    // Captured independent of resolution (a themeless parse still must not bake values in)
    ...(fill && !(srgb != null && !srgbHasMods)
      ? (() => {
          const raw = colorNodeXml(fill)
          return raw ? { colorNodeXml: raw } : {}
        })()
      : {}),
    ...(colorInherited ? { colorInherited } : {}),
    ...(highlight ? { highlight } : {}),
    ...(outline ? { outline } : {}),
    ...(outlineInherited ? { outlineInherited } : {}),
    ...(runShadow ? { shadow: runShadow } : {}),
    ...(gradient ? { gradient } : {}),
    ...(runGlow ? { glow: runGlow } : {}),
    ...(reflection ? { reflection: true } : {}),
    ...(hlink && (hlink['@_r:id'] != null || hlinkNamedAction)
      ? {
          hyperlinkRId: String(hlink['@_r:id'] ?? ''),
          ...(hlinkTarget ? { hyperlink: hlinkTarget } : {}),
          ...(hlink['@_action'] ? { hyperlinkAction: String(hlink['@_action']) } : {}),
          ...(hlink['@_tooltip'] ? { hyperlinkTooltip: String(hlink['@_tooltip']) } : {}),
        }
      : {}),
  }
}

// ── master/layout decoration layer ───────────────────────────────────

export interface DecorationOptions {
  /**
   * Footer-family placeholder types allowed to render (subset of ftr/sldNum/dt).
   * Such placeholders on the master show only when <p:hf> hasn't disabled them
   * and the slide has no placeholder of the same type.
   */
  hfTypes?: Set<string>
  /** Actual value of the slide-number field <a:fld type="slidenum"> (replaces the cached text) */
  slideNum?: number
  /** Skip non-placeholder shapes (showMasterSp="0"), keeping only the hf placeholders */
  hideShapes?: boolean
}

/**
 * Parse decoration-layer elements from layout/master XML (read-only render, not saved):
 * - Non-placeholder concrete shapes (logos/color bars/decor images/connectors/groups) are all kept;
 * - Placeholders keep only the footer family specified by opts.hfTypes (ftr/sldNum/dt);
 *   the rest (title/body/pic etc. are content carriers, overridden by the slide) are skipped.
 */
export function parseDecorations(
  xml: string,
  ctx: ParseContext,
  opts: DecorationOptions = {},
): SlideElement[] {
  let scan: ReturnType<typeof scanSlide>
  try {
    scan = scanSlide(xml)
  } catch {
    return []
  }
  const out: SlideElement[] = []
  scan.elements.forEach((sp, idx) => {
    const fragXml = xml.slice(sp.start, sp.end)
    // The decoration layer has no byte fidelity (never written back); the anchor is a placeholder
    const anchor: ByteAnchor = { spIndex: -(idx + 1), originalXml: '', range: [0, 0] }
    const el = parseShapeFragment(sp, fragXml, anchor, ctx)
    if (!el || el.type === 'passthrough') return
    const ph = (el as { placeholder?: string }).placeholder
    if (ph !== undefined) {
      if (!opts.hfTypes?.has(ph)) return
    } else if (/<p:ph[\s/>]/.test(fragXml) || opts.hideShapes) {
      // Untyped <p:ph idx="…"/> (body family) or picture/table placeholders: content carriers, skip
      return
    }
    if (opts.slideNum != null) substituteSlideNum(el, opts.slideNum)
    out.push(el)
  })
  return out
}

/** Recursively replace slidenum fields in element text with the actual slide number. */
function substituteSlideNum(el: SlideElement, num: number): void {
  if (el.type === 'group') {
    for (const c of (el as GroupElement).children) substituteSlideNum(c, num)
    return
  }
  const text = (el as TextElement).text
  if (!text) return
  for (const p of text.paragraphs) {
    for (const r of p.runs) {
      if (r.field === 'slidenum') r.text = String(num)
    }
  }
}

function intOr(v: any, dflt: number): number {
  if (v === undefined || v === null) return dflt
  const n = parseInt(v, 10)
  return Number.isNaN(n) ? dflt : n
}

/** `sz`/`spc` are integer hundredths of a point; a malformed value falls back rather than poisoning layout with NaN. */
function hundredthsOr(v: any, dflt: number | undefined): number | undefined {
  if (v === undefined || v === null) return dflt
  const n = parseInt(v, 10)
  return Number.isNaN(n) ? dflt : n / 100
}

export { EMU_PER_PT }
