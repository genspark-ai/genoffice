/**
 * Slide → RenderSlide builder — turns the pptx-engine Slide element tree into a
 * RenderTree with pixel geometry, resolved styles, and laid-out text (core of approach A).
 */
import type {
  Slide,
  SlideDeck,
  SlideElement,
  TextElement,
  TextRun,
  PictureElement,
  GroupElement,
  TableElement,
  ChartElement,
  PassthroughElement,
  ArrowEnd,
} from '@genoffice/pptx-engine'
// Subpath import: the renderer bundles this package, so pulling the engine's index
// (Node-only imports like node:crypto) would break the browser build
import { tableRowGridCols } from '@genoffice/pptx-engine/table-grid'
import {
  elementDurableId,
  elementAspectLocked,
  canGroupElement,
  elementLocked,
  groupChildDurableId,
} from '@genoffice/pptx-engine/identity'
import { isBackgroundLikeElement } from '@genoffice/pptx-engine/background-promote'
import {
  chartHasLabels,
  chartLabelSpec,
  comboSubKind,
  isAreaColumnCombo,
  lineSubKind,
  scatterSubKind,
} from '@genoffice/pptx-engine/chart-subkind'
import { buildChartNode } from './build-chart'
import type {
  RenderSlide,
  RenderNode,
  ShapeRenderNode,
  PictureRenderNode,
  RenderInkStroke,
  GroupRenderNode,
  TableRenderNode,
  TableCellRender,
  ChipRenderNode,
  ArrowEndRender,
} from './render-tree'
import {
  makeViewport,
  placeTransform,
  emuToPx,
  type Viewport,
  type PlacedBox,
  type ParentPlacement,
} from './coords'
import {
  resolveFill,
  resolveStroke,
  resolveShadow,
  resolveGlow,
  resolveReflection,
  type MediaResolver,
} from './fill'
import { layoutText, type TextLayoutInput } from './text-layout'
import { formatDateField } from './date-field'
import { HeuristicMetrics, type FontMetricsProvider } from './metrics'
import { bevelFaceColor, buildCellBevel } from './cell-bevel'
import {
  isConnectorPreset,
  isPillPreset,
  connectorPoints,
  connectorBezier,
  presetPolygon,
  actionButtonPath,
  presetPath,
} from './preset-geometry'
import {
  bevelMaterialFaceColor,
  isSheerColor,
  buildBevelFaces,
  wireframeOutline,
  buildExtrusion,
  contourUnderlay,
  outlinePath,
  type ExtrusionRender,
  inPlaneRotationDeg,
  flatCameraMirror,
  flattenSvgPath,
  ellipseRing,
  roundRectRing,
} from './scene3d'
import { pictureProjection, type PictureProjection } from './picture-3d'

export interface BuildOptions {
  /** Target canvas width (px); height follows the slide aspect ratio. */
  fitWidthPx: number
  /** Font metrics provider (heuristic by default; the frontend injects exact opentype metrics). */
  metrics?: FontMetricsProvider
  /** Image/fill mediaRef → dataUrl. */
  media?: MediaResolver
  /**
   * Current slide number (1-based): slidenum fields display it (model bytes untouched).
   * If omitted, the cached text in <a:fld> is used (which may be stale from before slides were moved).
   */
  slideNo?: number
  /** Date fields show this moment; unset keeps the text cached in the file. */
  now?: Date
  /** Line-breaking language for text with no language tag anywhere (unset = no East Asian
   *  rules; see TextLayoutInput.defaultEaLang). */
  defaultEaLang?: DefaultEaLang
}

type DefaultEaLang = TextLayoutInput['defaultEaLang']

/**
 * The text a field run shows now: the slide's number for slidenum, the current
 * date for a date field; null leaves the cached text.
 */
function fieldText(r: TextRun, num: number | undefined, now: Date | undefined): string | null {
  if (r.field === 'slidenum') return num != null ? String(num) : null
  return now && r.field ? formatDateField(r.field, now, r.lang) : null
}

/** Refresh field display (returns a replaced copy; returns the input as-is on no match, never mutates the model). */
function withFields(
  el: SlideElement,
  num: number | undefined,
  now: Date | undefined,
): SlideElement {
  if (el.type === 'group') {
    const g = el as GroupElement
    const children = g.children.map((c) => withFields(c, num, now))
    return children.some((c, i) => c !== g.children[i]) ? { ...g, children } : el
  }
  const text = (el as TextElement).text
  const shown = (r: TextRun) => fieldText(r, num, now) ?? r.text
  const hit = text?.paragraphs.some((p) => p.runs.some((r) => r.field && shown(r) !== r.text))
  if (!hit) return el
  return {
    ...el,
    text: {
      ...text!,
      paragraphs: text!.paragraphs.map((p) => ({
        ...p,
        runs: p.runs.map((r) => (r.field && shown(r) !== r.text ? { ...r, text: shown(r) } : r)),
      })),
    },
  } as SlideElement
}

const CHIP_LABEL: Record<string, string> = {
  chart: 'Chart',
  table: 'Table',
  smartart: 'SmartArt',
  ole: 'Embedded object',
  connector: 'Connector',
  media: 'Media',
  unknown: 'Unsupported element',
}

/** White-DC backing for a metafile picture, after any clrChange keyed to that white. */
function metafileDcColor(
  isMetafile: boolean,
  cc: { from: string; to: string } | undefined,
): { bgColor: string } | undefined {
  if (!isMetafile) return undefined
  if (!cc || !cc.from.toUpperCase().startsWith('#FFFFFF')) return { bgColor: '#FFFFFF' }
  const alpha = cc.to.length >= 9 ? parseInt(cc.to.slice(7, 9), 16) : 255
  // Keep the target's alpha: a semi-transparent recolor backs with a translucent panel
  return alpha > 0 ? { bgColor: cc.to } : undefined
}

export function buildRenderSlide(
  slide: Slide,
  size: SlideDeck['size'],
  opts: BuildOptions,
): RenderSlide {
  const vp = makeViewport(size, opts.fitWidthPx)
  const metrics = opts.metrics ?? new HeuristicMetrics()
  const subNum =
    opts.slideNo != null || opts.now
      ? (el: SlideElement) => withFields(el, opts.slideNo, opts.now)
      : (el: SlideElement) => el
  // <p:sp useBgFill="1">: painted with the slide's effective background (gradient geometry is
  // approximated in shape-local coords; such shapes are near-page-sized in practice)
  const subBg = (e: SlideElement): SlideElement => {
    if (e.type === 'group') {
      const g = e as GroupElement
      const children = g.children.map(subBg)
      return children.some((c, i) => c !== g.children[i]) ? { ...g, children } : e
    }
    return (e.type === 'shape' || e.type === 'text') &&
      (e as TextElement).useBgFill &&
      slide.background
      ? ({ ...e, fill: slide.background } as SlideElement)
      : e
  }
  const sub = (el: SlideElement): SlideElement => subBg(subNum(el))
  const nodes: RenderNode[] = []
  // master/layout decoration layer: drawn at the bottom (above the background, below content), read-only
  for (const el of slide.decorations ?? []) {
    const node = buildNode(sub(el), vp, metrics, opts.media, opts.defaultEaLang, { x: 0, y: 0 })
    if (node && node.type !== 'placeholder-chip') {
      node.decoration = true
      nodes.push(node)
    }
  }
  // Bottom-of-z-order contiguous full-page backgrounds (cloud-generated decks encode
  // the page background as ordinary shapes): marked so the interaction layer can
  // let marquee drags start on them without making them uneditable.
  let bgLeading = 0
  while (
    bgLeading < slide.elements.length &&
    isBackgroundLikeElement(slide.elements[bgLeading]!, size)
  ) {
    bgLeading += 1
  }
  for (const [i, el] of slide.elements.entries()) {
    const node = buildNode(sub(el), vp, metrics, opts.media, opts.defaultEaLang, { x: 0, y: 0 })
    if (node) {
      if (i < bgLeading) node.background = true
      nodes.push(node)
    }
    // chartUserShapes overlays ride on top of their chart, read-only like decorations
    for (const us of el.type === 'chart' ? ((el as ChartElement).userShapes ?? []) : []) {
      const n = buildNode(us, vp, metrics, opts.media, opts.defaultEaLang, { x: 0, y: 0 })
      if (n && n.type !== 'placeholder-chip') {
        n.decoration = true
        nodes.push(n)
      }
    }
  }
  // Hidden-slide flag (<p:sld show="0">). Same logic as the engine's readSlideHiddenXml,
  // inlined here as a small regex so we only depend on pptx-engine types (safe to bundle in the renderer).
  const sldOpen = /<p:sld\b[^>]*>/.exec(slide.bodyPrefix)?.[0]
  const hidden = !!sldOpen && /\sshow="0"/.test(sldOpen)
  return {
    widthPx: vp.widthPx,
    heightPx: vp.heightPx,
    scale: vp.scale,
    background: resolveFill(slide.background, vp, opts.media),
    ...(slide.bgOwn ? { bgOwn: true } : {}),
    ...(slide.masterSpHidden ? { bgGraphicsHidden: true } : {}),
    nodes,
    ...(hidden ? { hidden: true } : {}),
    partPath: slide.path,
  }
}

function buildNode(
  el: SlideElement,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media: MediaResolver | undefined,
  defaultEaLang: DefaultEaLang,
  parentOffset: ParentPlacement,
  parentGroup?: SlideElement,
): RenderNode | null {
  const node = buildNodeInner(el, vp, metrics, media, defaultEaLang, parentOffset, parentGroup)
  // Durable id attached centrally so every node kind (charts and placeholder
  // chips included) carries it — the AI projection prefers it over sourceId.
  // Group children resolve through the parent's bytes (their creationId lives
  // there), keeping the id continuous across group/ungroup.
  if (node) {
    const durable = parentGroup ? groupChildDurableId(parentGroup, el) : elementDurableId(el)
    if (durable) node.durableId = durable
    if (elementLocked(el, parentGroup)) node.locked = true
    if (elementAspectLocked(el, parentGroup)) node.aspectLocked = true
    if (!parentGroup && el.anchor?.originalXml.startsWith('<mc:') && !canGroupElement(el))
      node.noGroup = true
  }
  return node
}

function buildNodeInner(
  el: SlideElement,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media: MediaResolver | undefined,
  defaultEaLang: DefaultEaLang,
  parentOffset: ParentPlacement,
  topGroup?: SlideElement,
): RenderNode | null {
  const box = placeTransform(el.transform, vp, parentOffset)
  switch (el.type) {
    case 'text':
    case 'shape':
      return buildShape(el as TextElement, box, vp, metrics, media, defaultEaLang)
    case 'picture':
      return buildPicture(el as PictureElement, box, vp, media)
    case 'group':
      return buildGroup(el as GroupElement, box, vp, metrics, media, defaultEaLang, topGroup)
    case 'table':
      return buildTable(el as TableElement, box, vp, metrics, media, defaultEaLang)
    case 'chart': {
      const chartEl = el as ChartElement
      const appCreated = chartEl.descr === 'aislides-chart'
      // Unsupported chart types fall back to a placeholder chip
      const node =
        buildChartNode(
          `r_${el.id}`,
          el.id,
          appCreated ? chartEl.chart : withoutOwnDrawnParts(chartEl.chart),
          box,
          vp,
          metrics,
          media,
        ) ?? chipNode(el.id, box, 'chart', CHIP_LABEL['chart']!)
      if (appCreated && node.type === 'chart') {
        ;(node as import('./render-tree').ChartRenderNode).appCreated = true
      }
      if (node.type === 'chart') {
        ;(node as import('./render-tree').ChartRenderNode).styleInfo = chartStyleInfo(chartEl.chart)
        if (chartEl.chart.bgFill) {
          const bg = resolveFill(chartEl.chart.bgFill, vp, media)
          if (bg.kind !== 'none') (node as import('./render-tree').ChartRenderNode).bgFill = bg
        }
        if (chartEl.chart.border) {
          ;(node as import('./render-tree').ChartRenderNode).border = {
            color: chartEl.chart.border.color,
            widthPx: emuToPx(chartEl.chart.border.widthEmu, vp.scale),
          }
        }
        const plotRect = (node as import('./render-tree').ChartRenderNode).plotRect
        if (plotRect && chartEl.chart.plotFill) {
          const f = resolveFill(chartEl.chart.plotFill, vp, media)
          if (f.kind !== 'none') plotRect.fill = f
        }
        // chartUserShapes line overlays: fractions of the chart frame, drawn over the plot
        for (const ul of chartEl.chart.userLines ?? []) {
          ;(node as import('./render-tree').ChartRenderNode).axisLines.push({
            x1: ul.x1 * box.w,
            y1: ul.y1 * box.h,
            x2: ul.x2 * box.w,
            y2: ul.y2 * box.h,
            color: ul.color,
            widthPx: Math.max(emuToPx(ul.widthEmu, vp.scale), 0.75),
          })
        }
      }
      return node
    }
    case 'passthrough': {
      const pt = el as PassthroughElement
      // SmartArt read-only preview: pre-rendered drawing shapes rendered with group semantics
      // (diagram canvas coordinate size = frame ext, equivalent to chOff 0,0 / chExt ext)
      if (pt.previewShapes?.length) {
        // The drawing part is a generation-time cache: when the frame was resized
        // afterwards, its shapes keep the old coordinates. PowerPoint re-lays the diagram
        // out into the frame; approximate that by mapping the child space to the drawing
        // bounds so the group transform compresses the shapes into the frame.
        const fx = pt.transform.offset.cx
        const fy = pt.transform.offset.cy
        let bx = 0
        let by = 0
        for (const sh of pt.previewShapes) {
          const o = sh.transform?.offset
          if (!o) continue
          // rotation-aware visual bounds: a rotated box's raw offset can lie far outside
          // the frame while the shape itself fits (90deg-rotated boxes swap their extents)
          const th = (((sh.transform?.rot ?? 0) / 60000) * Math.PI) / 180
          const hw = Math.abs((o.cx / 2) * Math.cos(th)) + Math.abs((o.cy / 2) * Math.sin(th))
          const hh = Math.abs((o.cx / 2) * Math.sin(th)) + Math.abs((o.cy / 2) * Math.cos(th))
          bx = Math.max(bx, o.x + o.cx / 2 + hw)
          by = Math.max(by, o.y + o.cy / 2 + hh)
        }
        const pseudo: GroupElement = {
          id: pt.id,
          type: 'group',
          anchor: pt.anchor,
          transform: pt.transform,
          children: pt.previewShapes,
          // Small overshoots are intentional bleed (rotated accent lines cross the frame
          // edge; PowerPoint keeps them) - only a gross overflow marks a stale cache
          // (tdf-style resized frames overflow 2x+)
          childOffset: {
            x: 0,
            y: 0,
            cx: bx > fx * 1.2 ? bx : fx,
            cy: by > fy * 1.2 ? by : fy,
          },
        }
        const group = buildGroup(pseudo, box, vp, metrics, media, defaultEaLang)
        if (pt.diagram) {
          const { layout, items } = pt.diagram
          const sx = fx > 0 ? box.w / fx : 0
          const sy = fy > 0 ? box.h / fy : 0
          const nodes = (pt.diagram.nodes ?? []).map((n) => ({
            path: n.path,
            x: n.x * sx,
            y: n.y * sy,
            w: n.cx * sx,
            h: n.cy * sy,
            ...(n.rot ? { rot: n.rot } : {}),
            ...(n.own ? { own: true as const } : {}),
            ...(n.more ? { more: true as const } : {}),
          }))
          const slots = pt.diagram.slots?.map((slot) => ({
            ...(slot.path ? { path: slot.path } : {}),
            x: slot.x * sx,
            y: slot.y * sy,
            w: slot.cx * sx,
            h: slot.cy * sy,
            filled: slot.filled,
          }))
          group.smartArt = {
            layout: layout ?? '',
            items,
            nodes,
            ids: pt.diagram.ids ?? [],
            ...(pt.diagram.textOnly ? { textOnly: true } : {}),
            ...(pt.diagram.assts ? { assts: pt.diagram.assts } : {}),
            ...(pt.diagram.rtl ? { rtl: true as const } : {}),
            ...(pt.diagram.accent ? { accent: pt.diagram.accent } : {}),
            ...(pt.diagram.colors ? { colors: pt.diagram.colors } : {}),
            ...(pt.diagram.style ? { style: pt.diagram.style } : {}),
            ...(pt.diagram.recolor ? { recolor: true as const } : {}),
            ...(slots?.length ? { slots } : {}),
          } as GroupRenderNode['smartArt']
        }
        return group
      }
      // OLE read-only preview: the embedded preview image stretches to fill the frame (ignoring the
      // pic's own xfrm) over an opaque white canvas (metafile previews are often transparent);
      // the pic's own spPr fill, when authored, is that canvas (PowerPoint paints it behind the preview)
      if (pt.previewPicture) {
        const pic = buildPicture({ ...pt.previewPicture, id: pt.id }, box, vp, media)
        if (pic?.type === 'picture') {
          pic.ole = true
          if (!pic.fill) pic.bgColor = '#FFFFFF'
        }
        return pic
      }
      if (pt.noChip) return null
      return buildChip(pt, box)
    }
    default:
      return null
  }
}

/**
 * ArrowEnd (OOXML Stroke model) → ArrowEndRender (px sizes).
 * PowerPoint arrow sizing rules (ECMA-376 §20.1.8.27):
 *   sm / med / lg map to approximate multiples of line width (empirically):
 *   width:  sm≈2×lw, med≈3×lw, lg≈5×lw
 *   length: sm≈2×lw, med≈3×lw, lg≈5×lw
 * A 4px minimum keeps arrows visible.
 */
function resolveArrowEnd(end: ArrowEnd, strokeWidthEmu: number, scale: number): ArrowEndRender {
  const lw = Math.max(emuToPx(strokeWidthEmu, scale), 1)
  const sizeMultW = end.w === 'sm' ? 2 : end.w === 'lg' ? 5 : 3
  const sizeMultL = end.len === 'sm' ? 2 : end.len === 'lg' ? 5 : 3
  return {
    type: end.type as ArrowEndRender['type'],
    widthPx: Math.max(lw * sizeMultW, 4),
    lengthPx: Math.max(lw * sizeMultL, 4),
  }
}

/**
 * Normalized path (0..1) → local px: numeric tokens alternate x/y, multiplied by w/h
 * (M/L/C/Q all have an even coordinate count, so the alternation always holds).
 */
function scaleUnitPath(d: string, w: number, h: number): string {
  let i = 0
  return d
    .split(' ')
    .map((tok) => {
      const n = Number(tok)
      if (!Number.isFinite(n)) return tok
      return String(Math.round(n * (i++ % 2 === 0 ? w : h) * 100) / 100)
    })
    .join(' ')
}

function buildShape(
  el: TextElement,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media: MediaResolver | undefined,
  defaultEaLang: DefaultEaLang,
): ShapeRenderNode {
  const node: ShapeRenderNode = {
    id: `r_${el.id}`,
    type: el.type,
    box,
    sourceId: el.id,
    fill: resolveFill(el.fill, vp, media),
    ...(el.fillOverlay ? { fillOverlay: resolveFill(el.fillOverlay, vp, media) } : {}),
    ...(el.placeholder ? { placeholder: el.placeholder } : {}),
    ...(el.txBox ? { txBox: true } : {}),
    ...(el.presetGeometry ? { presetGeometry: el.presetGeometry } : {}),
    ...(el.softEdge ? { softEdgePx: emuToPx(el.softEdge, vp.scale) } : {}),
  }
  // Raw avLst values ride along for the edit layer (yellow adjust handles)
  if (el.adjust) node.adjust = { ...el.adjust }
  // custGeom: the normalized path is scaled to local px by the element box (mutually exclusive with preset, takes priority)
  if (el.customGeometry) {
    const g = el.customGeometry
    if (g.path) node.pathData = scaleUnitPath(g.path, box.w, box.h)
    if (g.fillPath) node.fillPathData = scaleUnitPath(g.fillPath, box.w, box.h)
    if (g.strokePath) node.strokePathData = scaleUnitPath(g.strokePath, box.w, box.h)
  } else if (el.presetGeometry === 'roundRect') {
    // roundRect corner radius: avLst adj (1/1000 %, default 16667≈16.7%) × short side; 50000 = pill
    const adj = el.adjust?.adj ?? 16667
    node.cornerRadiusPx = (Math.min(box.w, box.h) * Math.min(Math.max(adj, 0), 50000)) / 100000
  } else if (isPillPreset(el.presetGeometry)) {
    node.cornerRadiusPx = Math.min(box.w, box.h) / 2
  } else if (isConnectorPreset(el.presetGeometry)) {
    // Connectors: after baking flips into the points, clear the box flip flags (the render container no longer mirrors)
    const pts = connectorPoints(el.presetGeometry!, box.w, box.h, box.flipH, box.flipV, el.adjust)
    const isCurved = /^curvedConnector/.test(el.presetGeometry ?? '')
    const bezier = isCurved ? connectorBezier(pts) : undefined
    const strokeWidth = el.stroke?.width ?? 12700
    node.line = {
      points: pts,
      ...(bezier?.length ? { bezier } : {}),
      ...(el.stroke?.headEnd
        ? { headEnd: resolveArrowEnd(el.stroke.headEnd, strokeWidth, vp.scale) }
        : {}),
      ...(el.stroke?.tailEnd
        ? { tailEnd: resolveArrowEnd(el.stroke.tailEnd, strokeWidth, vp.scale) }
        : {}),
      ...(el.connection?.start || el.connection?.end ? { connected: true as const } : {}),
    }
    node.box = { ...box, flipH: false, flipV: false }
  } else if (el.presetGeometry && el.presetGeometry !== 'rect') {
    const poly = presetPolygon(el.presetGeometry, box.w, box.h, el.adjust)
    if (poly) node.polygonPoints = poly
    else {
      const p =
        presetPath(el.presetGeometry, box.w, box.h, el.adjust) ??
        actionButtonPath(el.presetGeometry, box.w, box.h)
      if (p) {
        if (p.path) node.pathData = p.path
        if (p.fillPath) node.fillPathData = p.fillPath
        if (p.strokePath) node.strokePathData = p.strokePath
        if (p.shadePath) node.shadePathData = p.shadePath
      }
    }
  }
  // Parsed spPr with neither <a:prstGeom> nor <a:custGeom> (and no placeholder geometry to
  // inherit): PowerPoint has nothing to fill or outline and draws the text alone (prod
  // deck: a generator dropped the geometry of a title bar that PowerPoint leaves
  // invisible). Editor-built elements without presetGeometry still render as rects.
  if (el.noGeometry) node.fill = { kind: 'none' }
  const stroke = el.noGeometry ? undefined : resolveStroke(el.stroke, vp)
  if (stroke) node.stroke = stroke
  const shadow = resolveShadow(el.shadow, vp)
  if (shadow) node.shadow = shadow
  const glow = resolveGlow(el.glow, vp)
  if (glow) node.glow = glow
  const reflection = resolveReflection(el.reflection, vp)
  if (reflection) node.reflection = reflection
  if (el.scene3d) {
    node.scene3d = el.scene3d
    applyScene3D(el, node, vp)
  }
  if (el.text && el.text.paragraphs.length) {
    node.text = layoutText({
      body: el.text,
      boxWidthPx: box.w,
      boxHeightPx: box.h,
      metrics,
      vp,
      media,
      defaultEaLang,
    })
  }
  return node
}

const QUARTER_POINT_EMU = 3175

/**
 * scene3d/sp3d: a camera with only an in-plane revolution spins the flat shape;
 * anything with a real 3D rotation or extrusion depth gets meshed, projected and
 * shaded (see scene3d.ts) — depth 0 projects just the tilted front cap.
 */
function applyScene3D(el: TextElement, node: ShapeRenderNode, vp: Viewport): void {
  if (node.line) return // connectors keep their polyline rendering
  const scene = el.scene3d!
  const spin = inPlaneRotationDeg(scene)
  const depthPx = emuToPx(scene.extrusionEmu ?? 0, vp.scale)
  const box = node.box
  let rings: number[][] | undefined
  if (node.pathData ?? node.fillPathData)
    rings = flattenSvgPath((node.pathData ?? node.fillPathData)!)
  else if (node.polygonPoints) rings = [node.polygonPoints]
  else if (node.presetGeometry === 'ellipse' || node.presetGeometry === 'circle')
    rings = [ellipseRing(box.w, box.h)]
  else if (node.cornerRadiusPx != null) rings = [roundRectRing(box.w, box.h, node.cornerRadiusPx)]
  else rings = [[0, 0, box.w, 0, box.w, box.h, 0, box.h]]
  if (!rings.length) return
  const fill = node.fill
  const frontSolid = fill.kind === 'solid' ? fill.color : undefined
  const gradientMid =
    fill.kind === 'gradient' && fill.stops.length
      ? fill.stops[Math.floor(fill.stops.length / 2)]!.color
      : undefined
  const frontColor = frontSolid ?? gradientMid ?? '#FFFFFF'
  if (spin != null) {
    if (spin !== 0) node.box = { ...node.box, rotationDeg: node.box.rotationDeg + spin }
    const outline = outlinePath(rings)
    // The shape's outline with its fill and line, as faces
    const flatFaces = (casterColor?: string): ExtrusionRender => ({
      faces: [
        {
          path: outline,
          color: node.fill.kind === 'solid' ? node.fill.color : frontColor,
          ...(fill.kind !== 'solid' ? { front: true } : {}),
        },
        ...(node.stroke
          ? [
              {
                path: outline,
                color: 'transparent',
                stroke: node.stroke.color,
                strokeWidthPx: node.stroke.widthPx,
                outline: true as const,
              },
            ]
          : []),
      ],
      shadowPath: outline,
      flat: true,
      ...(casterColor ? { casterColor } : {}),
    })
    let caster: string | undefined
    // Straight on a wireframe has no face: its outline as hairlines, and the whole shadow
    if (scene.material === 'legacyWireframe' && depthPx <= 0 && fill.kind !== 'none') {
      node.extrusion = wireframeOutline(outline, frontColor, {
        ...(node.stroke
          ? { strokeColor: node.stroke.color, strokeWidthPx: node.stroke.widthPx }
          : {}),
        hairlinePx: emuToPx(QUARTER_POINT_EMU, vp.scale),
      })
    }
    // Straight-on shape with a top bevel and no depth (SmartArt "Polished"/3D styles):
    // rig-shaded bands around the outline plus the (material-tinted) flat face. The rig
    // tints the face even when no bands are drawn (no bevel, or a rig without a band
    // calibration).
    else if (depthPx <= 0 && fill.kind !== 'none') {
      const bev = scene.bevelTop
        ? buildBevelFaces({
            rings,
            w: box.w,
            h: box.h,
            scene,
            frontColor,
            bevelPx: emuToPx(scene.bevelTop.wEmu, vp.scale),
            ...(node.stroke
              ? { strokeColor: node.stroke.color, strokeWidthPx: node.stroke.widthPx }
              : {}),
            ...(fill.kind !== 'solid' ? { frontUsesFill: true } : {}),
          })
        : null
      if (bev) node.extrusion = bev
      else if (fill.kind === 'solid') {
        const tinted = bevelMaterialFaceColor(fill.color, scene)
        if (tinted !== fill.color) {
          node.fill = { ...fill, color: tinted }
          // a see-through material dims the face, not the shadow under it
          if (isSheerColor(tinted) && tinted.slice(7) !== fill.color.slice(7).toLowerCase())
            caster = fill.color
        }
      }
      if (caster && (node.shadow || node.glow)) node.extrusion = flatFaces(caster)
    }
    // A contour is drawn straight on too. Laid under the shape's flat faces; where the
    // shape has none of its own, its outline with its fill and line stands for them.
    if (scene.contour && scene.contour.wEmu > 0 && fill.kind !== 'none') {
      const contour = { wPx: emuToPx(scene.contour.wEmu, vp.scale), color: scene.contour.color }
      const flat = node.extrusion ?? flatFaces(caster)
      node.extrusion = { ...flat, faces: [contourUnderlay(outline, contour), ...flat.faces] }
    }
    return
  }
  // PowerPoint colors the extruded walls with the outline color when one exists, else the fill.
  const sideColor = scene.extrusionColor ?? node.stroke?.color ?? frontColor
  const cast = planeShadowOffset(node)
  const ext = buildExtrusion({
    rings,
    w: box.w,
    h: box.h,
    depthPx,
    zPx: emuToPx(scene.zEmu ?? 0, vp.scale),
    scene,
    frontColor,
    sideColor,
    ...(scene.bevelTop && fill.kind !== 'none'
      ? {
          bevel: {
            wPx: emuToPx(scene.bevelTop.wEmu, vp.scale),
            hPx: emuToPx(scene.bevelTop.hEmu, vp.scale),
            preset: scene.bevelTop.preset,
          },
        }
      : {}),
    ...(scene.bevelBottom
      ? {
          bevelBottom: {
            wPx: emuToPx(scene.bevelBottom.wEmu, vp.scale),
            hPx: emuToPx(scene.bevelBottom.hEmu, vp.scale),
            preset: scene.bevelBottom.preset,
          },
        }
      : {}),
    ...(scene.contour
      ? { contour: { wPx: emuToPx(scene.contour.wEmu, vp.scale), color: scene.contour.color } }
      : {}),
    ...(node.stroke ? { strokeColor: node.stroke.color, strokeWidthPx: node.stroke.widthPx } : {}),
    ...(fill.kind !== 'solid' ? { frontUsesFill: true } : {}),
    ...(cast ? { shadowOffset: cast } : {}),
    hairlinePx: emuToPx(QUARTER_POINT_EMU, vp.scale),
  })
  if (ext) node.extrusion = ext
}

/**
 * A plain outer shadow's offset in the shape's own frame: the turn and flips of the box taken
 * out, so that straight on it falls where the slide's own axes put it.
 */
function planeShadowOffset(node: ShapeRenderNode): { x: number; y: number } | undefined {
  const s = node.shadow
  if (!s || s.inner || s.scaleX != null || s.scaleY != null || s.skewXDeg || s.skewYDeg)
    return undefined
  const a = (-node.box.rotationDeg * Math.PI) / 180
  const x = s.offsetX * Math.cos(a) - s.offsetY * Math.sin(a)
  const y = s.offsetX * Math.sin(a) + s.offsetY * Math.cos(a)
  return { x: node.box.flipH ? -x : x, y: node.box.flipV ? -y : y }
}

/** Picture shape geometry -> three clip channels (same preset implementation as shape geometry). */
function pictureClip(
  preset: string | undefined,
  box: PlacedBox,
  adjust?: Record<string, number>,
): PictureRenderNode['clip'] {
  if (!preset || preset === 'rect') return undefined
  if (preset === 'roundRect') {
    const adj = adjust?.adj ?? 16667
    return { cornerRadiusPx: (Math.min(box.w, box.h) * Math.min(Math.max(adj, 0), 50000)) / 100000 }
  }
  if (isPillPreset(preset)) return { cornerRadiusPx: Math.min(box.w, box.h) / 2 }
  if (preset === 'ellipse') {
    // ellipse goes through the Konva primitive channel in the render layer and produces no path; clip with an SVG two-arc path
    const rx = box.w / 2
    const ry = box.h / 2
    return {
      pathData: `M 0 ${ry} A ${rx} ${ry} 0 1 0 ${box.w} ${ry} A ${rx} ${ry} 0 1 0 0 ${ry} Z`,
    }
  }
  const poly = presetPolygon(preset, box.w, box.h, adjust)
  if (poly) return { polygonPoints: poly }
  const p = presetPath(preset, box.w, box.h, adjust)
  if (p?.path) return { pathData: p.path }
  return undefined
}

/** The frame's outline as rings, for the 3-D pass. */
function pictureRings(
  preset: string | undefined,
  clip: PictureRenderNode['clip'],
  box: PlacedBox,
): number[][] {
  const rect = [[0, 0, box.w, 0, box.w, box.h, 0, box.h]]
  if (!clip) return rect
  if (clip.polygonPoints) return [clip.polygonPoints]
  if (clip.cornerRadiusPx != null) return [roundRectRing(box.w, box.h, clip.cornerRadiusPx)]
  // the ellipse clip is two arcs, which the flattener does not read
  if (preset === 'ellipse' || !clip.pathData) return [ellipseRing(box.w, box.h, 96)]
  const rings = flattenSvgPath(clip.pathData)
  return rings.length ? rings : rect
}

/** The ink's strokes where the box now is: the frame they were read in follows the element. */
function inkStrokes(el: PictureElement, box: PlacedBox, vp: Viewport): RenderInkStroke[] {
  const { frame, pad, traces } = el.ink!
  const t = el.transform.offset
  const kx = box.w / (t.cx || 1)
  const ky = box.h / (t.cy || 1)
  const sx = Math.max(0, t.cx - pad.x * 2) / (frame.cx || 1)
  const sy = Math.max(0, t.cy - pad.y * 2) / (frame.cy || 1)
  return traces.map((trace) => ({
    color: trace.color,
    widthPx: emuToPx(trace.width, vp.scale),
    heightPx: emuToPx(trace.height, vp.scale),
    ...(trace.highlighter ? { highlighter: true as const } : {}),
    brush: { width: trace.width, height: trace.height },
    points: trace.points.map((v, i) =>
      i % 2 ? (pad.y + (v - frame.y) * sy) * ky : (pad.x + (v - frame.x) * sx) * kx,
    ),
  }))
}

function buildPicture(
  el: PictureElement,
  box: PlacedBox,
  vp: Viewport,
  media: MediaResolver | undefined,
): PictureRenderNode {
  const dataUrl = el.dataUrl ?? (el.mediaRef ? media?.(el.mediaRef) : undefined)
  // custGeom picture frame: clip the bitmap to the freeform path (normalized 0..1 → local px)
  const geomPath = el.customGeometry
    ? (el.customGeometry.path ?? el.customGeometry.fillPath)
    : undefined
  const clip = geomPath
    ? { pathData: scaleUnitPath(geomPath, box.w, box.h) }
    : pictureClip(el.presetGeometry, box, el.adjust)
  const stroke = resolveStroke(el.stroke, vp)
  let projection: PictureProjection | undefined
  if (el.scene3d) {
    // flat 180° camera: the bitmap content mirrors, so fold it into the container flips
    const m = el.scene3d.bevelTop ? null : flatCameraMirror(el.scene3d)
    if (m)
      box = {
        ...box,
        flipH: box.flipH !== m.flipH,
        flipV: box.flipV !== m.flipV,
        rotationDeg: box.rotationDeg + m.rotationDeg,
      }
    // a picture turned over this way is still flat: its contour goes around it as it does
    // around one seen straight on
    const scene =
      m && el.scene3d.contour
        ? { cameraPreset: 'orthographicFront', contour: el.scene3d.contour }
        : el.scene3d
    if ((!m || el.scene3d.contour) && !el.model3d) {
      const drawn = pictureProjection({
        scene,
        w: box.w,
        h: box.h,
        rings: pictureRings(el.presetGeometry, clip, box),
        scale: emuToPx(1, vp.scale),
        ...(stroke ? { strokeColor: stroke.color } : {}),
        padPx: stroke ? stroke.widthPx / 2 : 0,
      })
      if (drawn?.spinDeg) box = { ...box, rotationDeg: box.rotationDeg + drawn.spinDeg }
      projection = drawn?.projection
    }
  }
  // An EMF plays back on an opaque white DC: PowerPoint shows a white panel for one
  // that never paints its background (PlanS academy banner, measured). A WMF is
  // transparent: a legacy-deck table metafile over a tinted rectangle shows the tint.
  const isMetafile =
    typeof dataUrl === 'string' &&
    (/^data:image\/(x-)?(emf|emz)[;,]/.test(dataUrl) ||
      /^genoffice-slide-media:.*[?&]mime=image%2F(?:x-)?emf(?:&|$)/i.test(dataUrl))
  const node: PictureRenderNode = {
    id: `r_${el.id}`,
    type: 'picture',
    box,
    sourceId: el.id,
    ...(dataUrl ? { dataUrl } : {}),
    ...(clip ? { clip } : {}),
    ...(el.srcRect ? { srcRect: el.srcRect } : {}),
    ...(el.opacity != null ? { opacity: el.opacity } : {}),
    ...(el.softEdge ? { softEdgePx: emuToPx(el.softEdge, vp.scale) } : {}),
    ...(el.media ? { media: el.media.kind } : {}),
    ...(el.model3d ? { model3d: { ...el.model3d.rot } } : {}),
    ...(el.ink ? { ink: inkStrokes(el, box, vp) } : {}),
    ...(el.redact ? { redact: el.redact } : {}),
    ...(el.name ? { name: el.name } : {}),
    ...(el.descr ? { descr: el.descr } : {}),
    ...(el.fill && el.fill.type !== 'none' ? { fill: resolveFill(el.fill, vp, media) } : {}),
    // clrChange applies to the metafile playback result including that white DC:
    // a clrChange keyed to white recolors the backing (an alpha-0 target drops it —
    // tdf113163's black master bg shows through); other keys leave the DC white
    // an authored spPr fill is that DC background and is drawn behind the image instead
    ...(el.fill && el.fill.type !== 'none'
      ? {}
      : (metafileDcColor(isMetafile, el.clrChange) ?? {})),
    ...(el.duotone ? { duotone: el.duotone } : {}),
    ...(el.lum ? { lum: el.lum } : {}),
    ...(el.clrChange ? { clrChange: el.clrChange } : {}),
    ...(el.biLevel != null ? { biLevel: el.biLevel } : {}),
    ...(el.scene3d ? { scene3d: el.scene3d } : {}),
    ...(projection ? { projection } : {}),
    ...(el.imgEffects ? { imgEffects: el.imgEffects } : {}),
  }
  if (stroke) node.stroke = stroke
  const shadow = resolveShadow(el.shadow, vp)
  if (shadow) node.shadow = shadow
  const glow = resolveGlow(el.glow, vp)
  if (glow) node.glow = glow
  const reflection = resolveReflection(el.reflection, vp)
  if (reflection) node.reflection = reflection
  return node
}

function buildGroup(
  el: GroupElement,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media: MediaResolver | undefined,
  defaultEaLang: DefaultEaLang,
  // a member's lock list and creation id are read from the bytes of its top-level group
  topGroup: SlideElement = el,
): GroupRenderNode {
  // Child coordinate system: child element EMU coords are based on <a:chOff>/<a:chExt>.
  // The size difference between the group box and the child coordinate system (the group
  // was scaled as a whole; ext/chExt may be non-uniform) is **baked into child geometry**
  // at placement time (position/size converted to group-local px by scale), while font
  // size and stroke width keep their declared values unscaled -- group scaling only
  // affects geometry, and text lays out in the scaled box at the
  // original font size (MS-OE376 §2.1.1360/2.1.1364). The render container no longer
  // stretches as a whole (which would make line-wrap widths wrong and distort glyphs
  // non-uniformly). childScaleX/Y are still written on the node so the edit pipeline can
  // convert between group-local px and child EMU.
  const ch = el.childOffset
  const chX = ch?.x ?? el.transform.offset.x
  const chY = ch?.y ?? el.transform.offset.y
  const chCx = ch?.cx || el.transform.offset.cx
  const chCy = ch?.cy || el.transform.offset.cy
  const chWpx = emuToPx(chCx, vp.scale)
  const chHpx = emuToPx(chCy, vp.scale)
  const childScaleX = chWpx > 0 ? box.w / chWpx : 1
  const childScaleY = chHpx > 0 ? box.h / chHpx : 1
  const parentOffset: ParentPlacement = {
    x: -emuToPx(chX, vp.scale) * childScaleX,
    y: -emuToPx(chY, vp.scale) * childScaleY,
    scaleX: childScaleX,
    scaleY: childScaleY,
  }

  const children: RenderNode[] = []
  for (const child of el.children ?? []) {
    const c = buildNode(child, vp, metrics, media, defaultEaLang, parentOffset, topGroup)
    if (c) children.push(c)
  }
  return {
    id: `r_${el.id}`,
    type: 'group',
    box,
    sourceId: el.id,
    children,
    ...(Math.abs(childScaleX - 1) > 1e-6 ? { childScaleX } : {}),
    ...(Math.abs(childScaleY - 1) > 1e-6 ? { childScaleY } : {}),
  }
}

/**
 * Table → TableRenderNode. Cell coordinates are relative to the table's top-left (px).
 * Columns and rows render at their EMU sizes (the grid is authoritative; the frame ext
 * is often stale). Row height is a minimum in PPT: rows whose wrapped cell text needs
 * more space grow to fit it, and the node box grows with the total so nothing is clipped.
 */
function buildTable(
  el: TableElement,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media: MediaResolver | undefined,
  defaultEaLang: DefaultEaLang,
): TableRenderNode {
  // a:gridCol w is authoritative in PowerPoint: a stale frame cx (generator tools write
  // placeholder exts) never squeezes the columns — the table renders at its grid width,
  // just like rows ignore a stale cy below. Group placement bakes ext/chExt scaling into
  // the box, so recover that factor from box vs the element's own ext (1 outside groups,
  // where box comes from the same ext — a stale ext still cancels out).
  const extWpx = emuToPx(el.transform?.offset.cx ?? 0, vp.scale)
  const extHpx = emuToPx(el.transform?.offset.cy ?? 0, vp.scale)
  const groupScaleX = extWpx > 0 ? box.w / extWpx : 1
  const groupScaleY = extHpx > 0 ? box.h / extHpx : 1
  const colPx = el.colWidths.map((w) => emuToPx(w, vp.scale) * groupScaleX)
  // a:tr h is an absolute minimum height (h=0 → size to content); PowerPoint ignores a
  // stale frame cy and recomputes the table height from the rows
  const rowPx = el.rowHeights.map((h) => emuToPx(h, vp.scale) * groupScaleY)
  // Prefix sums → start of each column
  const colX: number[] = [0]
  for (const w of colPx) colX.push(colX[colX.length - 1]! + w)
  const totalW = colX[colX.length - 1]!
  if (Math.abs(totalW - box.w) > 0.5) box = { ...box, w: totalW }

  // Measure pass: grow any row whose cell content wraps taller than the stored height
  // (rowSpan cells are skipped — their height is ambiguous to attribute to one row).
  el.rows.forEach((row, r) => {
    const gridCols = tableRowGridCols(row)
    row.forEach((cell, tcIdx) => {
      const cIdx = gridCols[tcIdx]!
      if (cell.merged || (cell.rowSpan ?? 1) > 1) return
      if (!cell.text || !cell.text.paragraphs.length) return
      const x = colX[cIdx] ?? 0
      const w = (colX[Math.min(cIdx + (cell.gridSpan ?? 1), colX.length - 1)] ?? x) - x
      if (cell.text.vert) {
        // vertical text runs down the cell: the row grows to hold it unwrapped, up to the slide height
        const p = layoutText({
          // start-aligned, so the extent is the text's own and not its place in the probe box
          body: {
            ...cell.text,
            paragraphs: cell.text.paragraphs.map((para) => ({
              ...para,
              align: 'left',
              rtl: false,
            })),
          },
          boxWidthPx: w,
          boxHeightPx: vp.heightPx,
          metrics,
          vp,
          media,
          defaultEaLang,
          trimEdgeSpacing: true,
        })
        const needed = Math.min(p.contentHeight + p.insets.t + p.insets.b, vp.heightPx)
        if (needed > (rowPx[r] ?? 0)) rowPx[r] = needed
        return
      }
      const probe = layoutText({
        body: cell.text,
        boxWidthPx: w,
        boxHeightPx: rowPx[r] ?? 0,
        metrics,
        vp,
        media,
        defaultEaLang,
        trimEdgeSpacing: true,
      })
      // PowerPoint sizes auto rows by the glyph extent (last baseline + descent), not
      // the line-box sum — with explicit lnSpc the box extends below the ink (18pt probe)
      const needed = (probe.inkBottom ?? probe.contentHeight) + probe.insets.t + probe.insets.b
      if (needed > (rowPx[r] ?? 0)) rowPx[r] = needed
    })
  })
  el.rows.forEach((row, r) => {
    const gridCols = tableRowGridCols(row)
    row.forEach((cell, tcIdx) => {
      const cIdx = gridCols[tcIdx]!
      const span = cell.rowSpan ?? 1
      if (cell.merged || span <= 1) return
      if (!cell.text || !cell.text.paragraphs.length) return
      const x = colX[cIdx] ?? 0
      const w = (colX[Math.min(cIdx + (cell.gridSpan ?? 1), colX.length - 1)] ?? x) - x
      const count = Math.min(span, rowPx.length - r)
      if (count <= 0) return
      let cur = 0
      for (let i = 0; i < count; i++) cur += rowPx[r + i] ?? 0
      const probe = layoutText({
        body: cell.text,
        boxWidthPx: w,
        boxHeightPx: cur,
        metrics,
        vp,
        media,
        defaultEaLang,
        trimEdgeSpacing: true,
      })
      const needed = (probe.inkBottom ?? probe.contentHeight) + probe.insets.t + probe.insets.b
      if (needed > cur) {
        const extra = (needed - cur) / count
        for (let i = 0; i < count; i++) rowPx[r + i] = (rowPx[r + i] ?? 0) + extra
      }
    })
  })

  const rowY: number[] = [0]
  for (const h of rowPx) rowY.push(rowY[rowY.length - 1]! + h)
  const totalH = rowY[rowY.length - 1]!
  if (totalH > box.h + 0.5) box = { ...box, h: totalH }

  const cells: TableCellRender[] = []
  el.rows.forEach((row, r) => {
    const gridCols = tableRowGridCols(row)
    row.forEach((cell, tcIdx) => {
      const cIdx = gridCols[tcIdx]!
      const gridSpan = cell.gridSpan ?? 1
      if (cell.merged) return
      const rowSpan = cell.rowSpan ?? 1
      const xLogical = colX[cIdx] ?? 0
      const y = rowY[r] ?? 0
      const w = (colX[Math.min(cIdx + gridSpan, colX.length - 1)] ?? xLogical) - xLogical
      const h = (rowY[Math.min(r + rowSpan, rowY.length - 1)] ?? y) - y
      // rtl="1" mirrors the grid: logical column 1 renders rightmost (style banding and
      // firstCol/lastCol regions stay on logical indices; only geometry flips)
      const x = el.rtl ? totalW - xLogical - w : xLogical
      const out: TableCellRender = {
        x,
        y,
        w,
        h,
        row: r,
        col: tcIdx,
        ...(gridSpan > 1 ? { gridSpan } : {}),
        ...(rowSpan > 1 ? { rowSpan } : {}),
        // PowerPoint anchors a cell's tiled picture to the table box, not the cell: each
        // cell shows the part of the picture under it (photo-mosaic layout)
        fill: resolveFill(cell.fill, vp, media, { x: -x, y: -y, w: totalW, h: totalH }),
      }
      // cell3D: PowerPoint darkens the face and shades four bevel bands; only a solid
      // fill has a base color to shade (picture/gradient cells keep their plain fill)
      if (cell.bevel && out.fill.kind === 'solid') {
        const bw = Math.min(emuToPx(cell.bevel.widthEmu, vp.scale), w / 2, h / 2)
        if (bw >= 0.5) {
          out.bevel = buildCellBevel(out.fill.color, bw, cell.bevel.preset, cell.bevel.lightDir)
          out.fill = { kind: 'solid', color: bevelFaceColor(out.fill.color) }
        }
      }
      const borders: NonNullable<TableCellRender['borders']> = {}
      for (const k of ['l', 'r', 't', 'b'] as const) {
        const s = resolveStroke(cell.borders?.[k], vp)
        // Mirrored geometry puts a cell's logical-left edge on the visual right
        if (s) borders[el.rtl && k === 'l' ? 'r' : el.rtl && k === 'r' ? 'l' : k] = s
      }
      if (Object.keys(borders).length) out.borders = borders
      if (cell.text && cell.text.paragraphs.length) {
        out.text = layoutText({
          body: cell.text,
          boxWidthPx: w,
          boxHeightPx: h,
          metrics,
          vp,
          media,
          defaultEaLang,
          trimEdgeSpacing: true,
        })
      }
      cells.push(out)
    })
  })

  return {
    id: `r_${el.id}`,
    type: 'table',
    box,
    sourceId: el.id,
    cells,
    ...(el.bgFill ? { bgFill: resolveFill(el.bgFill, vp, media) } : {}),
    gridX: colX,
    gridY: rowY,
    ...(el.rtl ? { rtl: true } : {}),
    ...(el.styleFlags ? { styleFlags: el.styleFlags } : {}),
  }
}

// the kinds written before PowerPoint's own were added are listed under the entry they draw as
const entryOf = <K extends string>(kind: K) =>
  (kind === 'scatter'
    ? 'scatterStraightMarkers'
    : kind === 'comboBarLine'
      ? 'comboBarLineSecondary'
      : kind) as
    Exclude<K, 'scatter' | 'comboBarLine'> | 'scatterStraightMarkers' | 'comboBarLineSecondary'

/**
 * Tick marks, drop lines and high-low lines are drawn at this app's own length and weight,
 * which is not PowerPoint's measured one: a chart from another application is drawn
 * without them, as it was.
 */
function withoutOwnDrawnParts(m: ChartElement['chart']): ChartElement['chart'] {
  if (!m.dropLines && !m.hiLowLines && !m.valAxis?.majorTickOut && !m.catAxis?.majorTickOut)
    return m
  const { dropLines: _drop, hiLowLines: _hiLow, ...rest } = m
  const plain = <A extends { majorTickOut?: boolean }>(ax: A | undefined) => {
    if (!ax) return ax
    const { majorTickOut: _tick, ...axis } = ax
    return axis as A
  }
  return {
    ...rest,
    ...(m.valAxis ? { valAxis: plain(m.valAxis) } : {}),
    ...(m.catAxis ? { catAxis: plain(m.catAxis) } : {}),
  }
}

/** The Change Chart Type entry a model is, or none when no entry describes it */
function chartPresetKind(
  m: ChartElement['chart'],
  kind: import('./render-tree').ChartStyleInfo['kind'],
): import('./render-tree').ChartStyleInfo['presetKind'] {
  if (kind === 'unknown') return undefined
  const stacked = m.grouping === 'stacked' || m.grouping === 'percentStacked'
  const suffix = m.grouping === 'percentStacked' ? 'PercentStacked' : 'Stacked'
  if (m.stock) return m.stock.upDownBars ? 'stockOHLC' : 'stockHLC'
  if (m.surface) {
    if (m.surface.threeD) return m.surface.wireframe ? 'surfaceWireframe3D' : 'surface3D'
    return m.surface.wireframe ? 'contourWireframe' : 'contour'
  }
  if (kind === 'surface') return undefined
  if (m.kind === 'scatter')
    return m.series.some((s) => s.bubbleSizes)
      ? m.series.some((s) => s.bubble3D)
        ? 'bubble3D'
        : 'bubble'
      : entryOf(scatterSubKind(m))
  if (m.kind === 'line' && m.line3D) return 'line3D'
  if (m.kind === 'line') return `line${stacked ? suffix : ''}${lineSubKind(m) || 'Markers'}`
  if (m.kind === 'area' && m.area3D) return `area3D${stacked ? suffix : ''}`
  if (m.kind === 'area' && stacked) return `area${suffix}`
  if (kind === 'comboBarLine') return entryOf(comboSubKind(m))
  if (isAreaColumnCombo(m)) return 'comboAreaColumn'
  if (m.kind === 'bar' && m.bar3D && (kind === 'bar3D' || kind === 'barStacked')) {
    if (m.barDir === 'bar')
      return m.grouping === 'standard' ? undefined : `barH3D${stacked ? suffix : ''}`
    return m.grouping === 'standard' ? 'bar3DStandard' : `bar3D${stacked ? suffix : ''}`
  }
  if (m.kind === 'bar' && m.barDir === 'bar') {
    if (kind === 'bar') return 'barH'
    return kind === 'barStacked' ? `barH${suffix}` : undefined
  }
  return kind === 'barStacked' && m.grouping === 'percentStacked' ? 'barPercentStacked' : kind
}

/** ChartModel → style summary echoed to the Ribbon (kind maps to EditChartOp semantics; horizontal bars count as bar). */
function chartStyleInfo(m: ChartElement['chart']): import('./render-tree').ChartStyleInfo {
  const kind =
    m.kind === 'bar'
      ? m.series.some((s) => s.plotKind === 'line')
        ? 'comboBarLine'
        : m.grouping === 'stacked' || m.grouping === 'percentStacked'
          ? 'barStacked'
          : m.pseudo3D
            ? 'bar3D'
            : 'bar'
      : m.kind === 'pie'
        ? (m.holePct ?? 0) > 0
          ? 'doughnut'
          : m.pseudo3D
            ? 'pie3D'
            : 'pie'
        : m.kind
  const presetKind = chartPresetKind(m, kind)
  const labelSpec = chartLabelSpec(m)
  return {
    kind,
    ...(presetKind ? { presetKind } : {}),
    legendPos: m.legendPos == null ? 'none' : m.legendPos === 'tr' ? 'r' : m.legendPos,
    dataLabels: chartHasLabels(m),
    gridlines: !!m.valAxis?.gridColor,
    ...(labelSpec ? { dataLabelSpec: labelSpec } : {}),
    ...(m.valAxis?.majorTickOut ? { valAxisTickOut: true } : {}),
    ...(m.catAxis?.majorTickOut ? { catAxisTickOut: true } : {}),
    ...(m.catAxis?.hidden ? { catAxisHidden: true } : {}),
    ...(m.catAxis?.lineHidden ? { catAxisLineHidden: true } : {}),
    ...(m.dropLines ? { dropLines: true } : {}),
    ...(m.hiLowLines ? { hiLowLines: true } : {}),
    ...(m.valAxis?.minorGridColor || m.valAxis?.minorGridAuto ? { minorGridlines: true } : {}),
    ...(m.dataTable ? { dataTable: true } : {}),
    ...(m.catAxis?.gridColor ? { catGridlines: true } : {}),
    ...(m.catAxis?.minorGridColor || m.catAxis?.minorGridAuto ? { catMinorGridlines: true } : {}),
    ...(m.kind === 'pie' && (m.holePct ?? 0) > 0 ? { holeSizePct: m.holePct } : {}),
    ...(m.title ? { title: m.title } : {}),
    ...(m.kind === 'pie' && m.series.length === 1 && m.series[0]!.name
      ? { autoTitle: m.series[0]!.name }
      : {}),
    ...(m.catAxis?.title ? { catAxisTitle: m.catAxis.title } : {}),
    ...(m.valAxis?.title ? { valAxisTitle: m.valAxis.title } : {}),
    ...(m.gapWidthPct != null ? { gapWidthPct: m.gapWidthPct } : {}),
    ...(m.overlapPct ? { overlapPct: m.overlapPct } : {}),
    ...(m.valAxis?.hidden ? { valAxisHidden: true } : {}),
  }
}

function buildChip(el: PassthroughElement, box: PlacedBox): ChipRenderNode {
  return chipNode(el.id, box, el.kind, CHIP_LABEL[el.kind] ?? el.kind)
}

function chipNode(sourceId: string, box: PlacedBox, kind: string, label: string): ChipRenderNode {
  return {
    id: `r_${sourceId}`,
    type: 'placeholder-chip',
    box,
    sourceId,
    kind,
    label,
  }
}
