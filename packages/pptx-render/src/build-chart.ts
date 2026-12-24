/**
 * Chart layouter — ChartModel (pptx-engine parse) → ChartRenderNode (draw primitives).
 *
 * Same idea as text layout: all geometry (ticks, bar widths, polyline points,
 * legend, wedge angles) is computed to px here; Konva only draws. Supports
 * line / area / bar (columns + horizontal bars: clustered + stacked + percent
 * stacked) / pie (incl. doughnut) / scatter / radar, and bar+line/area combos
 * (series.plotKind). Combos support a secondary value axis (series.secondaryAxis:
 * independent right-side range + tick labels). Unrecognized types fall back to a
 * placeholder chip upstream.
 */
import type { ChartModel, ChartWall, Fill } from '@genoffice/pptx-engine'
import type { ChartRenderNode } from './render-tree'
import type { PlacedBox } from './coords'
import { emuToPx, ptToPx, type Viewport } from './coords'
import type { FontMetricsProvider, RunStyle } from './metrics'
import { resolveFill, type MediaResolver } from './fill'
import {
  AREA_SLAB,
  FACE_SHADE,
  LINE_RIBBON,
  STAGE_FIT,
  WALL_THICKNESS_PER_PCT,
  eyeDistance,
  fitStage,
  hullOf,
  paintOrder,
  pieSolid,
  polyPath,
  resolveView3D,
  gradientBandCount,
  gradientBands,
  gradientColorAt,
  type StageGradient,
  shadeOfNormal,
  solidFaces,
  sphereDiscs,
  taperAt,
  type BarShape3D,
  type SolidSpec,
  type Vec3,
} from './chart-3d'

/** Default series palette (approximation of PowerPoint's default theme accent sequence). */
const PALETTE = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47']

function arrayMax(values: readonly number[], initial = -Infinity): number {
  let result = initial
  for (const value of values) result = Math.max(result, value)
  return result
}

function arrayMin(values: readonly number[], initial = Infinity): number {
  let result = initial
  for (const value of values) result = Math.min(result, value)
  return result
}

// PowerPoint chart text defaults to the theme minor font (Calibri in practice);
// metrics resolve it through the Carlito alias so widths match PPT
const LABEL_FONT = 'Calibri'

/** Default gridline grays (PPT-measured): legacy no-style-part charts use much darker lines. */
function gridDefaults(model: ChartModel): { major: string; minor?: string } {
  return model.hasStylePart ? { major: '#E6E6E6' } : { major: '#868686', minor: '#B7B7B7' }
}

/** Major gridline color: explicit spPr wins; the parser fallback is replaced by the style-aware default. */
function majorGridColor(
  ax: { gridColor?: string; gridColorAuto?: boolean } | undefined,
  model: ChartModel,
): string | undefined {
  if (!ax?.gridColor) return undefined
  return ax.gridColorAuto ? gridDefaults(model).major : ax.gridColor
}

/** Minor gridline color: explicit wins; a bare <c:minorGridlines/> draws only on no-style charts. */
function minorGridColor(
  ax: { minorGridColor?: string; minorGridAuto?: boolean } | undefined,
  model: ChartModel,
): string | undefined {
  return ax?.minorGridColor ?? (ax?.minorGridAuto ? gridDefaults(model).minor : undefined)
}

/** Series/wedge default colors: the file theme's accent1..6 when available, else the fixed approximation. */
function chartPalette(model: ChartModel): string[] {
  return model.themePalette?.length ? model.themePalette : PALETTE
}

/** Chart body text size (pt): chartSpace-level c:txPr default, else 10pt. */
function chartTextPt(model: ChartModel): number {
  return model.defaultTextPt ?? 10
}

/** Chart text typeface: the part's own txPr font (Arial, theme minor …), else Calibri. */
function chartFont(model: ChartModel): string {
  return model.fontFamily ?? LABEL_FONT
}

/** Multiply an #RRGGBB color's channels (pseudo-3D face shading); non-hex passes through. */
// Modern charts carry a chartStyle part whose label defaults are gray; legacy charts
// (python-pptx, Office 2007-era) have none and PowerPoint renders their labels black
function chartLabelDefault(model: ChartModel): string {
  return model.defaultTextColor ?? (model.hasStylePart ? '#666666' : '#000000')
}

/** Line/scatter stroke without an explicit width: legacy no-style-part charts draw 2.25pt (Office 2007 default). */
function defaultLineWidthPx(model: ChartModel, scale: number): number {
  return Math.max(1.5, ptToPx(model.hasStylePart ? 1.5 : 2.25, scale))
}

function shade(color: string, f: number): string {
  const m = /^#([0-9a-f]{6})$/i.exec(color)
  if (!m) return color
  const ch = (i: number) =>
    Math.min(255, Math.round(parseInt(m[1]!.slice(i, i + 2), 16) * f))
      .toString(16)
      .padStart(2, '0')
  return `#${ch(0)}${ch(2)}${ch(4)}`
}

/** Pseudo-3D extrusion faces for one bar (top + right, painter-ready before the front rect). */
function barFaces(
  x: number,
  y: number,
  w: number,
  h: number,
  d: number,
  color: string,
): Array<{ d: string; fill: string }> {
  const top = `M ${x} ${y} L ${x + w} ${y} L ${x + w + d} ${y - d} L ${x + d} ${y - d} Z`
  const side = `M ${x + w} ${y} L ${x + w + d} ${y - d} L ${x + w + d} ${y + h - d} L ${x + w} ${y + h} Z`
  return [
    { d: top, fill: shade(color, 1.18) },
    { d: side, fill: shade(color, 0.78) },
  ]
}

/** prstDash → Konva dash array, scaled by line width (PowerPoint-like proportions). */
function dashArray(val: string | undefined, widthPx: number): number[] {
  const u = Math.max(widthPx, 1)
  switch (val) {
    case 'dot':
      return [u, 3 * u]
    case 'sysDot':
      return [u, u]
    case 'sysDash':
      return [3 * u, u]
    case 'lgDash':
      return [8 * u, 3 * u]
    case 'dashDot':
      return [4 * u, 3 * u, u, 3 * u]
    case 'lgDashDot':
      return [8 * u, 3 * u, u, 3 * u]
    case 'lgDashDotDot':
      return [8 * u, 3 * u, u, 3 * u, u, 3 * u]
    case 'sysDashDot':
      return [3 * u, u, u, u]
    case 'sysDashDotDot':
      return [3 * u, u, u, u, u, u]
    default:
      return [4 * u, 3 * u]
  }
}

/**
 * What the chart frame itself carries, laid on a built chart node: the chart-area fill and
 * border, the plot-area fill, and the line overlays drawn over the plot.
 */
export function dressChartNode(
  node: ChartRenderNode,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  media?: MediaResolver,
): void {
  if (model.bgFill) {
    const bg = resolveFill(model.bgFill, vp, media)
    if (bg.kind !== 'none') node.bgFill = bg
  }
  if (model.border) {
    node.border = {
      color: model.border.color,
      widthPx: emuToPx(model.border.widthEmu, vp.scale),
    }
  }
  if (node.plotRect && model.plotFill) {
    const f = resolveFill(model.plotFill, vp, media)
    if (f.kind !== 'none') node.plotRect.fill = f
  }
  // chartUserShapes line overlays: fractions of the chart frame, drawn over the plot
  for (const ul of model.userLines ?? []) {
    node.axisLines.push({
      x1: ul.x1 * box.w,
      y1: ul.y1 * box.h,
      x2: ul.x2 * box.w,
      y2: ul.y2 * box.h,
      color: ul.color,
      widthPx: Math.max(emuToPx(ul.widthEmu, vp.scale), 0.75),
    })
  }
}

export function buildChartNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media?: MediaResolver,
): ChartRenderNode | null {
  const node = buildChartNodeTitled(id, sourceId, model, box, vp, metrics, media)
  if (node && model.fontFamily) for (const l of node.labels) l.fontFamily ??= model.fontFamily
  return node
}

function buildChartNodeTitled(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media?: MediaResolver,
): ChartRenderNode | null {
  // Seriesless chart: PowerPoint exports a blank frame — no plot, not even the title
  // (probe: title-only <c:barChart> with no <c:ser>); chartSpace fill/border still apply
  if (!model.series.length) return emptyChartNode(id, sourceId, box)
  if (!model.title) {
    const node = buildChartNodeInner(id, sourceId, model, box, vp, metrics, media)
    if (node) extrudeBars(node, model)
    return node
  }
  // With a title: the content area yields a top row; shift everything down and draw the title
  // centered on top. Explicit c:title size wins (txPr default, else the first rich run);
  // otherwise PowerPoint's auto title is 18pt whatever the chart's default text size
  // (probe: chartSpace txPr 10pt and 18pt both render the title at 18pt).
  const titleSizePx = ptToPx(model.titlePt ?? 18, vp.scale)
  const titleBold = model.titleBold ?? true
  const titleSpcPx = model.titleSpcPt ? ptToPx(model.titleSpcPt, vp.scale) : 0
  const titleFont = model.titleFontFamily ?? chartFont(model)
  const measureTitle = (t: string) =>
    metrics.measure(t, {
      fontFamily: titleFont,
      fontSizePx: titleSizePx,
      bold: titleBold,
      italic: !!model.titleItalic,
    }) +
    titleSpcPx * t.length
  // PowerPoint wraps the title inside ~80% of the frame width and stacks lines at 1.17em
  // below a 0.55em top gap (probe: 4"/6"/8" frames, 3–12 word titles)
  const titleLines = applyCaps(model.title, model.titleCaps)
    .split('\n')
    .flatMap((para) => wrapToWidth(para.trim(), Math.max(box.w * 0.8, 40), measureTitle))
  const titleH = titleSizePx * (0.5 + 1.17 * titleLines.length) - 1
  // A manual plot layout already positions the plot in full-frame fractions (title space
  // included), so the content must not shrink or shift — but only the cartesian builder
  // consumes plotLayout; pie/scatter/radar still lay out from the (shrunk) frame
  const manual =
    (!!model.plotLayout &&
      (model.kind === 'line' ||
        model.kind === 'area' ||
        model.kind === 'bar' ||
        model.kind === 'pie')) ||
    // <c:overlay val="1"/>: the title floats over the plot without reserving space
    !!model.titleOverlay
  // The legend's auto "top" slot still sits below the title when the frame is not shrunk
  const node = buildChartNodeInner(
    id,
    sourceId,
    model,
    manual ? box : { ...box, h: Math.max(box.h - titleH, 10) },
    vp,
    metrics,
    media,
    manual && !model.titleOverlay ? titleH : 0,
  )
  if (!node) return null
  if (!manual) shiftChartNode(node, titleH)
  extrudeBars(node, model)
  node.box = box
  titleLines.forEach((line, i) => {
    node.labels.push({
      text: line,
      x: Math.max((box.w - measureTitle(line)) / 2, 4),
      y: titleSizePx * 0.55 + i * titleSizePx * 1.17,
      fontSizePx: titleSizePx,
      color:
        model.titleColor ?? model.defaultTextColor ?? (model.hasStylePart ? '#333333' : '#000000'),
      bold: titleBold,
      ...(model.titleFontFamily ? { fontFamily: model.titleFontFamily } : {}),
      ...(model.titleItalic ? { italic: true } : {}),
      ...(titleSpcPx ? { letterSpacingPx: titleSpcPx } : {}),
    })
  })
  return node
}

const ROT_BAND_MAX_FRAC = 0.4
// Data-table header cells: line pitch and padding fitted on 2/7/10-line PowerPoint headers
const DT_HEADER_PITCH_EM = 1.6
const DT_HEADER_PAD_EM = 1.05
const DT_KEY_EM = 1.7
/** Data table series rows (PowerPoint measured) */
const DT_ROW_EM = 2
/** Horizontal-bar tables draw their own category header row; PowerPoint packs the rows
 *  tighter there (measured on a production deck: 1.44em header, 1.375em rows) */
const DT_HBAR_ROW_EM = 1.375
const DT_HBAR_HEADER_EM = 1.44

/** Origin of a -90° (bottom-to-top) data label whose horizontal top-left would be (cx - w/2, y). */
export function rotatedLabelOrigin(
  cx: number,
  y: number,
  w: number,
  size: number,
  inside: boolean,
): { x: number; y: number } {
  return { x: cx - size * 0.55, y: inside ? y + size * 0.55 + w / 2 : y + size }
}

/** The room a category label takes along its axis when it lies across it (turned 90° under
 *  a column, level beside a bar) and when it slants at 45°, in em: one line of Calibri,
 *  measured square to the text. PowerPoint measured on one-word names at 10pt and 18pt,
 *  6 to 30 beside bars and twelve under columns. */
export const CROWDED_LABEL_PITCH_EM = { across: 1.22, slanted: 1.22 * Math.SQRT2 }

/** The category axis of a 3-D stage counts as this much of its drawn length when PowerPoint
 *  fits names to it: level names, the 45° step and the interval all come about 8% early
 *  (10 to 18pt names, 4 to 30 categories, columns and bars) */
export const STAGE_AXIS_FILL = 0.92
/** A stage's value labels stand this far left of its front edge (PowerPoint: 9 to 13pt at
 *  10pt text, 23pt at 18pt) */
const STAGE_VALUE_GAP_EM = 1
/** Right-angle 3-D columns keep the same room beside the stage whatever the frame's width:
 *  left of the value labels and right of the back wall, in points (PowerPoint: 12 to 15 and
 *  16 to 20 in frames 240 to 920pt wide) */
const STAGE_COLUMN_SIDE_PT = { left: 13, right: 18 }
/** and over and under it: the back wall's top stands `topPt` and half a value label under
 *  the frame's top, the floor's front `underPt` and `underEm` over the band of the names
 *  (PowerPoint: tops at 15, 17 and 19pt for 10, 14 and 18pt text in frames 240 to 920pt
 *  wide; 26, 34 and 41pt under the stage, a line of level names included) */
const STAGE_COLUMN_ROOM = {
  topPt: 10,
  topEm: 0.5,
  underPt: 7.5,
  underEm: 0.275,
  underTurnedEm: -0.075,
}
/** Right-angle 3-D bars: the room left of the names, right of the back wall and over the
 *  stage in points, and from its floor to the legend or the frame in em and points, the
 *  value labels between (PowerPoint: 9 to 12, 19 to 22, 13.5 and 42 at 18pt text in frames
 *  240 to 576pt wide; 14 to 16 over and 25 to 26 under the stage at 10pt) */
const STAGE_BAR_ROOM = { leftPt: 10, rightPt: 20, topPt: 13.5, underEm: 1.94, underPt: 7 }
const HBAR_LABEL_MAX_FRAC = 0.35
/** Names beside 2-D bars end this far left of the plot (PowerPoint: 9pt at 10pt text, 17pt
 *  at 18pt) */
const HBAR_LABEL_GAP_EM = 0.95
/** A turned name ends this far under its axis (PowerPoint: 0.65em at 90°, 0.85em at 45°,
 *  10 to 18pt) */
const turnedLabelGapEm = (rotCos: number): number => 0.65 + 0.28 * rotCos
/** A top or bottom legend breaks into rows once its entries, each asking its text, its key
 *  and this much around them, are wider than the frame; the rows stand this far apart
 *  (PowerPoint: three 18pt entries share a row at 300pt and not at 240, three 10pt at 120) */
const LEGEND_ENTRY_EM = 1.4
const LEGEND_ROW_EM = 1.55
/** A top or bottom legend takes one line of its text and this much around it, in points
 *  whatever the text size (PowerPoint: 34pt at 18pt text, 24pt at 10pt) */
const LEGEND_BAND = { lineEm: 1.22, padPt: 12 }

const legendPadPx = (vp: Viewport): number => ptToPx(LEGEND_BAND.padPt, vp.scale)

export function legendBand(
  textWs: number[],
  sizePx: number,
  frameW: number,
  padPx: number,
  keyW = 0,
): { cols: number; rows: number; h: number } {
  const asks = textWs.map((w) => w + keyW + sizePx * LEGEND_ENTRY_EM)
  const cols =
    asks.reduce((a, b) => a + b, 0) <= frameW
      ? Math.max(asks.length, 1)
      : Math.max(Math.floor(frameW / arrayMax(asks, 1)), 1)
  const rows = Math.max(Math.ceil(asks.length / cols), 1)
  return { cols, rows, h: sizePx * (LEGEND_BAND.lineEm + LEGEND_ROW_EM * (rows - 1)) + padPx }
}

/** The rows of a legend band that a frame `frameH` high holds whole: the rest are not drawn
 *  (PowerPoint: two of three 18pt rows in a frame 90pt high) */
function legendRowsHeld(rows: number, sizePx: number, padPx: number, frameH: number): number {
  let held = rows
  while (held > 1 && sizePx * (LEGEND_BAND.lineEm + LEGEND_ROW_EM * (held - 1)) + padPx > frameH)
    held--
  return held
}

/** Where entry `i` of a legend in rows stands: every column as wide as the widest entry, the
 *  block centred, its last row on the frame's bottom (or its first under the top) */
function legendBandSpot(
  i: number,
  band: { cols: number; rows: number },
  itemWs: number[],
  sizePx: number,
  box: { w: number; h: number },
  pad: number,
  top: number | null,
): { x: number; y: number } {
  const colW = arrayMax(itemWs, 0)
  const x0 = Math.max((box.w - colW * band.cols) / 2, pad)
  const row = Math.floor(i / band.cols)
  const y0 = top ?? Math.max(pad, box.h - pad - sizePx * (1.2 + LEGEND_ROW_EM * (band.rows - 1)))
  return { x: x0 + (i % band.cols) * colW, y: y0 + row * sizePx * LEGEND_ROW_EM }
}

function seriesLegendBand(
  model: ChartModel,
  sizePx: number,
  measure: (text: string, sizePx: number) => number,
  frameW: number,
  padPx = 0,
): { cols: number; rows: number; h: number } {
  const names = model.series.some((s) => s.name) ? model.series.map((s) => s.name ?? '') : []
  return legendBand(
    model.legendLayout ? [] : names.map((t) => measure(t, sizePx)),
    sizePx,
    frameW,
    padPx,
  )
}

/** Level names stack as many lines as this share of the frame height holds */
const LEVEL_BAND_MAX_FRAC = 0.35

/** The lines of each name lying level in slots `slotW` wide, or null when a word of one is
 *  wider than its slot or a name needs more than `maxLines` */
export function levelLabelLines(
  cats: string[],
  slotW: number,
  maxLines: number,
  measure: (t: string) => number,
  padded = false,
): string[][] | null {
  // CJK names break anywhere: they wrap a little short of the slot, and a line may run a
  // little over it where a mark that cannot open a line is carried back; the cells of a
  // data table (`padded`) give every name that play
  const cjk = cats.map((c) => padded || CJK_RE.test(c))
  const wrapped = cats.map((c, i) => wrapToWidth(c, slotW * (cjk[i] ? 0.95 : 1), measure))
  const fits = wrapped.every(
    (ls, i) => ls.length <= maxLines && ls.every((l) => measure(l) <= slotW * (cjk[i] ? 1.05 : 1)),
  )
  return fits ? wrapped : null
}

/** A name turned 90° runs across its slot in lines no longer than `maxLen`; what the
 *  slot's `maxLines` cannot hold is cut after a whole word, or inside the only one */
export function turnedLabelLines(
  text: string,
  maxLen: number,
  maxLines: number,
  measure: (t: string) => number,
): string[] {
  const lines = wrapToWidth(text, maxLen, measure)
  const kept = lines.slice(0, Math.max(maxLines, 1))
  const cut = kept.length < lines.length
  const last = kept.length - 1
  if (!cut && measure(kept[last]!) <= maxLen) return kept
  const words = kept[last]!.split(' ')
  const dots = '\u2026'
  while (cut && words.length > 1 && measure(words.join(' ') + dots) > maxLen) words.pop()
  const whole = words.join(' ')
  kept[last] =
    cut && measure(whole + dots) <= maxLen
      ? whole + dots
      : truncateToWidth(cut ? whole + dots : whole, maxLen, measure)
  return kept
}

/** Every how many-th name is drawn beside an axis `axisLen` long with `count` categories */
export function crowdedLabelSkip(axisLen: number, count: number, emPx: number): number {
  const room = Math.floor(axisLen / (emPx * CROWDED_LABEL_PITCH_EM.across))
  return room >= 1 ? Math.max(Math.ceil(count / room), 1) : Math.max(count, 1)
}

/** A name the band cuts short still slants while it is no wider than the room between two
 *  drawn names (PowerPoint: 18pt names cut to a letter slant at 0.88 and 1.02 of that room,
 *  10pt and 18pt ones stay turned at 1.08 to 1.22) */
const SLANTED_CUT_FIT = 1.05

/** Names too wide to lie level under their columns: thinned until they fit turned 90°, and
 *  slanted at 45° when what is left has the room for it, or when the band under the axis
 *  cuts them to no more than that room (`slantedCutW`: the widest drawn name as cut at 45°) */
export function crowdedLabelMode(
  axisLen: number,
  count: number,
  emPx: number,
  slantedCutW?: (skip: number) => number,
  slantFit = 1,
): { rotDeg: -45 | -90; skip: number } {
  const skip = crowdedLabelSkip(axisLen, count, emPx)
  const pitch = (axisLen / Math.max(count, 1)) * skip
  const slant =
    pitch >= emPx * CROWDED_LABEL_PITCH_EM.slanted * slantFit ||
    (!!slantedCutW && slantedCutW(skip) <= pitch * SLANTED_CUT_FIT)
  return { rotDeg: slant ? -45 : -90, skip }
}

/** Under a 3-D stage the names slant from this much more room than under a flat plot
 *  (PowerPoint: twelve 18pt names turned at 1.03 of the flat room, slanted at 1.12) */
const STAGE_SLANT_FIT = 1.05

/** A band lower than this holds no slanted name: the names stay turned (PowerPoint: slanted
 *  where this layout's band is 1.5em and 1.8em, turned where it is 1.2em and where the plot
 *  has collapsed) */
const SLANTED_BAND_MIN_EM = 1.4

/** The widest name drawn at every `skip`-th category, as a band `bandMax` high cuts it at 45° */
function slantedCutWidth(
  cats: string[],
  skip: number,
  bandMax: number,
  emPx: number,
  measure: (t: string) => number,
): number {
  if (bandMax < emPx * SLANTED_BAND_MIN_EM) return Infinity
  const maxW = turnedLabelMaxW(bandMax, emPx, Math.SQRT1_2, Math.SQRT1_2)
  return arrayMax(
    cats.filter((_, i) => i % skip === 0).map((c) => measure(truncateToWidth(c, maxW, measure))),
    0,
  )
}

/** The longest a turned name reaching `bandMax` under its axis: a slanted line counts whole */
const turnedLabelMaxW = (bandMax: number, emPx: number, rotSin: number, rotCos: number): number =>
  rotSin > 0.01
    ? Math.max(bandMax - emPx * CROWDED_LABEL_PITCH_EM.across * rotCos, 0) / rotSin
    : Infinity

/** The ellipsis of a name cut on one line hangs over its band towards the axis: how far the
 *  name is pulled along itself (PowerPoint: cut names start on the axis at 90° and half an
 *  em nearer it at 45°, whole ones 0.7em under it; 10pt and 18pt) */
const cutNamePull = (lines: string[], measure: (t: string) => number): number =>
  lines.length === 1 && lines[0]!.endsWith('\u2026') ? measure('\u2026') : 0

/** How long the longest of the names' lines is from the far end of its band */
const turnedReach = (names: string[][], measure: (t: string) => number): number =>
  arrayMax(
    names.map((ls) => arrayMax(ls.map(measure), 0) - cutNamePull(ls, measure)),
    0,
  )

/** Trim to `maxW` with a trailing ellipsis (PowerPoint's rotated-label overflow). */
export function truncateToWidth(
  text: string,
  maxW: number,
  measure: (t: string) => number,
): string {
  if (!(maxW < Infinity) || measure(text) <= maxW) return text
  const chars = Array.from(text)
  if (chars.length < 2) return text
  // PowerPoint keeps the first letter however little room there is
  let lo = 1
  let hi = chars.length - 1
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2)
    if (measure(chars.slice(0, mid).join('') + '\u2026') <= maxW) lo = mid
    else hi = mid - 1
  }
  return chars.slice(0, lo).join('').trimEnd() + '\u2026'
}

/** cap="all" upper-cases at display time (PowerPoint keeps the authored text). */
export function applyCaps(text: string, caps: boolean | undefined): string {
  return caps ? text.toUpperCase() : text
}

const CJK_CHAR_RE =
  /[\u3000-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\uff00-\uffef\uac00-\ud7af]/g
const CJK_RE = new RegExp(CJK_CHAR_RE.source)
const KINSOKU_NO_START =
  '\u3001\u3002\uff0c\uff0e\uff09\u300d\u300f\u3011\u3015\u3009\u300b\uff5d\uff3d\u30fc\u3041\u3043\u3045\u3047\u3049\u3063\u3083\u3085\u3087\u308e\u30a1\u30a3\u30a5\u30a7\u30a9\u30c3\u30e3\u30e5\u30e7\u30ee\u30f5\u30f6\u30fb\u3005\uff1f\uff01\uff1a\uff1b'
const KINSOKU_NO_END = '\uff08\u300c\u300e\u3010\u3014\u3008\u300a\uff5b\uff3b'

/** Greedy word-wrap to a pixel width; an overlong word stays on its own line unless it is
 *  CJK text, which breaks per character (no word boundaries, PowerPoint wraps it anywhere). */
function wrapToWidth(text: string, maxW: number, measure: (t: string) => number): string[] {
  if (measure(text) <= maxW) return [text]
  const words = text.split(/\s+/).filter(Boolean)
  const lines: string[] = []
  let cur = ''
  const flush = () => {
    if (cur) lines.push(cur)
    cur = ''
  }
  for (const w of words) {
    const cand = cur ? `${cur} ${w}` : w
    if (cur && measure(cand) > maxW) {
      flush()
      cur = w
    } else {
      cur = cand
    }
    if (measure(cur) > maxW && CJK_RE.test(cur)) {
      // katakana runs are words: they only split when one alone overflows the line
      const units = cur.match(/[\u30a0-\u30ff]+|[\s\S]/gu) ?? []
      cur = ''
      const place = (u: string): void => {
        if (cur && measure(cur + u) > maxW) {
          // kinsoku: closing marks / small kana never open a line, opening brackets never end
          // one; the break walks back past a whole cluster (small kana + long vowel mark)
          const canBreakAt = (i: number) =>
            !KINSOKU_NO_START.includes(i < cur.length ? cur[i]! : u[0]!) &&
            !KINSOKU_NO_END.includes(cur[i - 1]!)
          let k = cur.length
          while (k > 1 && !canBreakAt(k)) k--
          const carry = cur.slice(k)
          cur = cur.slice(0, k)
          flush()
          cur = carry
        }
        if (u.length > 1 && measure(cur + u) > maxW) Array.from(u).forEach(place)
        else cur += u
      }
      units.forEach(place)
    }
  }
  flush()
  return lines
}

/** Pseudo-3D bars: extrusion faces (top + right) behind every bar rect. */
function extrudeBars(node: ChartRenderNode, model: ChartModel): void {
  if (!model.pseudo3D || !node.bars.length) return
  const faces: NonNullable<ChartRenderNode['paths']> = []
  for (const b of node.bars) {
    const d = Math.min(Math.max(Math.min(b.w, b.h) * 0.35, 3), 14)
    faces.push(...barFaces(b.x, b.y, b.w, b.h, d, b.color))
  }
  node.paths = [...faces, ...(node.paths ?? [])]
}

/** Shifts all chart draw primitives vertically (moving the content area down after the title claims space). */
function shiftChartNode(node: ChartRenderNode, dy: number): void {
  for (const g of node.gridLines) {
    g.y1 += dy
    g.y2 += dy
  }
  for (const a of node.axisLines) {
    a.y1 += dy
    a.y2 += dy
  }
  for (const l of node.labels) l.y += dy
  for (const b of node.bars) b.y += dy
  for (const p of node.polylines)
    for (let i = 1; i < p.points.length; i += 2) p.points[i] = p.points[i]! + dy
  for (const m of node.markers) m.y += dy
  for (const s of node.swatches) s.y += dy
  for (const w of node.wedges ?? []) w.cy += dy
  for (const p of node.paths ?? []) p.dy = (p.dy ?? 0) + dy
  for (const p of node.picks ?? []) {
    if ('cy' in p) p.cy += dy
    else if ('py' in p) p.py += dy
    else if ('poly' in p) for (let i = 1; i < p.poly.length; i += 2) p.poly[i] = p.poly[i]! + dy
    else if ('y1' in p) {
      p.y1 += dy
      p.y2 += dy
    } else p.y += dy
  }
  if (node.plotRect) node.plotRect.y += dy
}

function pickRect(
  node: ChartRenderNode,
  row: number,
  pt: number,
  rect: { x: number; y: number; w: number; h: number },
): void {
  ;(node.picks ??= []).push({ row, pt, ...rect })
}

type BarLabelPos = 'outEnd' | 'inEnd' | 'ctr'

/**
 * The position a bar's label takes: the one the file names where bars have it, else beyond
 * the end of a clustered bar and the middle of a stacked segment. A stacked bar has no
 * outside end (PowerPoint does not offer it there), so one is never drawn beyond its segment.
 */
function barLabelPos(model: ChartModel, stacked: boolean): BarLabelPos {
  const said = model.dataLabelPos
  if (said === 'inEnd' || said === 'ctr') return said
  return stacked ? 'ctr' : 'outEnd'
}

/**
 * Where a bar's label lies along the bar's length, between the bar's ends `lo` and `hi` on
 * screen: the middle for `ctr`, else the near edge of a text `extent` long, a `margin`
 * inside or outside the end the value points to. One rule for columns (top to bottom) and
 * bars (left to right), clustered and stacked.
 */
function barLabelAlong(
  pos: BarLabelPos,
  lo: number,
  hi: number,
  tipAtLo: boolean,
  extent: number,
  margin: number,
  beyond = 0,
): number {
  if (pos === 'ctr') return (lo + hi) / 2
  if (pos === 'inEnd') return tipAtLo ? lo + margin : hi - margin - extent
  return tipAtLo ? lo - margin - extent - beyond : hi + margin + beyond
}

/** Whether an axis has a line to draw, and so tick marks: not when it is deleted or its line is switched off */
const axisLineDrawn = (ax: { hidden?: boolean; lineHidden?: boolean } | undefined): boolean =>
  !ax?.hidden && !ax?.lineHidden

/** How far a major tick mark stands out from its axis line */
const majorTickLen = (scale: number): number => ptToPx(4, scale)

/** The tick PowerPoint draws for a stock series' `dot` marker: half the marker size long, a quarter thick */
function stockDotTick(sizePt: number, scale: number): { lenPx: number; widthPx: number } {
  return { lenPx: ptToPx(sizePt / 2, scale), widthPx: Math.max(1, ptToPx(sizePt / 4, scale)) }
}

type PickPoint = { x: number; y: number; pt: number }

/**
 * The picks of a series drawn through its points: each point, and when a line joins them
 * each half of a segment for the point it ends at. A fill reaches the series, not one point.
 */
function pickLine(
  node: ChartRenderNode,
  row: number,
  at: PickPoint[],
  opts: { line: boolean; widthPx: number; markerR: number; closed?: boolean },
): void {
  const picks = (node.picks ??= [])
  const fill = 'series' as const
  if (opts.line && at.length >= 2) {
    const last = opts.closed ? at.length : at.length - 1
    for (let i = 0; i < last; i++) {
      const a = at[i]!
      const b = at[(i + 1) % at.length]!
      const mx = (a.x + b.x) / 2
      const my = (a.y + b.y) / 2
      picks.push({ row, pt: a.pt, fill, x1: a.x, y1: a.y, x2: mx, y2: my, tol: opts.widthPx })
      picks.push({ row, pt: b.pt, fill, x1: mx, y1: my, x2: b.x, y2: b.y, tol: opts.widthPx })
    }
  }
  for (const p of at) picks.push({ row, pt: p.pt, fill, px: p.x, py: p.y, r: opts.markerR })
}

/**
 * The picks of a filled band: the strip around each point, from halfway to its neighbours,
 * between the band's top and `bottom`; the point itself sits on the top edge.
 */
function pickArea(node: ChartRenderNode, row: number, top: PickPoint[], bottom: number[]): void {
  const picks = (node.picks ??= [])
  const fill = 'series' as const
  const mid = (a: number, b: number) => (a + b) / 2
  top.forEach((p, i) => {
    const l = top[i - 1] ?? p
    const r = top[i + 1] ?? p
    const bl = bottom[i - 1] ?? bottom[i]!
    const br = bottom[i + 1] ?? bottom[i]!
    const poly = [
      ...[mid(l.x, p.x), mid(l.y, p.y), p.x, p.y, mid(r.x, p.x), mid(r.y, p.y)],
      ...[mid(r.x, p.x), mid(br, bottom[i]!), p.x, bottom[i]!, mid(l.x, p.x), mid(bl, bottom[i]!)],
    ]
    picks.push({ row, pt: p.pt, fill, poly })
  })
  for (const p of top) picks.push({ row, pt: p.pt, fill, px: p.x, py: p.y, r: 0 })
}

/** Per-point picture/gradient fill (c:dPt blipFill) → bar `fill`; solid colors stay on `color`. */
function pointFillResolver(vp: Viewport, media?: MediaResolver) {
  return (f: Fill | undefined) => {
    if (!f) return {}
    const rf = resolveFill(f, vp, media)
    return rf.kind === 'none' ? {} : { fill: rf }
  }
}

function buildChartNodeInner(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media?: MediaResolver,
  /** Height already taken by a title drawn over this box (manual plot layouts) */
  titleTopPx = 0,
): ChartRenderNode | null {
  if (model.kind === 'pie') return buildPieNode(id, sourceId, model, box, vp, metrics, titleTopPx)
  if (model.kind === 'scatter') return buildScatterNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'radar') return buildRadarNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'surface') return buildSurfaceNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'funnel') return buildFunnelNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'sunburst') return buildSunburstNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'treemap') return buildTreemapNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'waterfall') return buildWaterfallNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'histogram' || model.kind === 'pareto')
    return buildBinnedNode(id, sourceId, model, box, vp, metrics)
  if (model.kind === 'boxWhisker') return buildBoxWhiskerNode(id, sourceId, model, box, vp, metrics)
  // 3-D bars in every grouping and direction, 3-D lines and 3-D areas stand on the stage,
  // together where a plot area holds more than one of them; a chart that mixes them with a
  // flat type, or horizontal bars with another type, stays on the flat pipeline
  const stageKinds = new Set(model.series.map((s) => s.plotKind ?? model.kind))
  if (
    (model.kind === 'bar' || model.kind === 'line' || model.kind === 'area') &&
    [...stageKinds].every((k) =>
      k === 'bar' ? model.bar3D : k === 'line' ? model.line3D : k === 'area' && model.area3D,
    ) &&
    !(stageKinds.size > 1 && model.barDir === 'bar')
  ) {
    const staged = buildStage3DNode(id, sourceId, model, box, vp, metrics)
    if (staged) return staged
  }
  if (model.kind === 'bar' && model.barDir === 'bar') {
    return buildHBarNode(id, sourceId, model, box, vp, metrics, media)
  }
  if (model.kind !== 'line' && model.kind !== 'bar' && model.kind !== 'area') return null

  const grouping =
    model.kind === 'bar' ? (model.grouping ?? 'clustered') : (model.grouping ?? 'standard')
  const stacked = grouping === 'stacked' || grouping === 'percentStacked'
  // an area group beside another leading type stacks by its own grouping
  const areaGrouping = model.areaGrouping ?? grouping
  const areaStacked = areaGrouping === 'stacked' || areaGrouping === 'percentStacked'
  // Combo charts: each series dispatches by its own plotKind (bars draw bars, line/area draw lines), sharing the category axis
  const serKind = (ser: (typeof model.series)[number]) => ser.plotKind ?? model.kind
  const barSeriesIdx = model.series
    .map((s, i) => i)
    .filter((i) => serKind(model.series[i]!) === 'bar')
  // Dual axis: line/area series on the secondary axis use an independent right-side range (bar series always use the primary axis so stacking semantics hold)
  const numVals = (s: (typeof model.series)[number]) =>
    s.values.filter((v): v is number => v != null)
  let secVals = model.series.filter((s) => s.secondaryAxis && serKind(s) !== 'bar').flatMap(numVals)
  let priVals = model.series
    .filter((s) => !(s.secondaryAxis && serKind(s) !== 'bar'))
    .flatMap(numVals)
  // No data on the primary axis (all series on the secondary) → degrade to a single axis to avoid an empty range
  if (!priVals.length) {
    priVals = secVals
    secVals = []
  }
  const onSecAxis = (ser: (typeof model.series)[number]) =>
    secVals.length > 0 && !!ser.secondaryAxis && serKind(ser) !== 'bar'

  const node: ChartRenderNode = {
    id,
    type: 'chart',
    box,
    sourceId,
    gridLines: [],
    axisLines: [],
    labels: [],
    bars: [],
    polylines: [],
    markers: [],
    swatches: [],
  }

  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  // With a data table the category labels become its header row and take the table's
  // text style (PowerPoint measured: 9pt axis txPr, labels drawn at the 12pt table size)
  const dt = model.dataTable
  const catLabelSizePx = ptToPx(
    dt?.sizePt ?? model.catAxis?.labelSizePt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const catLabelColor = dt?.textColor ?? model.catAxis?.labelColor ?? labelColor
  const catLinePitch = catLabelSizePx * (dt ? DT_HEADER_PITCH_EM : 1.2)
  const style = (sizePx: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  })
  const measure = (text: string, sizePx: number) => metrics.measure(text, style(sizePx))
  // Ideographs advance a full em; a metrics provider without the CJK face under-measures
  // them, which would wrap category labels too loosely
  const catSpcPx = model.catAxis?.labelSpcPt ? ptToPx(model.catAxis.labelSpcPt, vp.scale) : 0
  const measureCat = (text: string) => {
    const cjk = text.match(CJK_CHAR_RE)?.length ?? 0
    const rest = cjk ? text.replace(CJK_CHAR_RE, '') : text
    return (
      (rest ? measure(rest, catLabelSizePx) : 0) + cjk * catLabelSizePx + catSpcPx * text.length
    )
  }
  const cats = displayCategories(model).map((c) => applyCaps(c, model.catAxis?.labelCaps))

  const palette = chartPalette(model)
  const seriesColor = (i: number) =>
    model.series[i]?.color ?? palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!
  const pointFill = pointFillResolver(vp, media)

  // ── Value range + nice ticks (primary/secondary axes independent) ──
  if (!priVals.length) return null
  const catCount = arrayMax(
    model.series.map((s) => s.values.length),
    Math.max(model.categories.length, 1),
  )
  // Percent stacked: normalize each value to its category share (%) — stacking only applies to bar series
  // Pure line charts stack their lines in stacked/percentStacked grouping (PPT accumulates
  // per category); in combos the overlay lines stay raw
  const isStackSer = (s: (typeof model.series)[number]) => {
    const k = serKind(s)
    return k === 'bar' || k === 'area' || (model.kind === 'line' && k === 'line')
  }
  const catAbsTotals = Array.from({ length: catCount }, (_, i) =>
    model.series.reduce((a, s) => a + (isStackSer(s) ? Math.abs(s.values[i] ?? 0) : 0), 0),
  )
  const valueAt = (si: number, i: number): number | null => {
    const v = model.series[si]?.values[i]
    if (v == null) return null
    if (grouping !== 'percentStacked' || !isStackSer(model.series[si]!)) return v
    const total = catAbsTotals[i] || 1
    return (v / total) * 100
  }
  // Stacked: bar series ranges use per-category positive/negative stack sums; overlaid line/area series use raw values
  let dataMax: number
  let dataMin: number
  if (stacked) {
    const stackIdx = model.series.map((s, i) => (isStackSer(s) ? i : -1)).filter((i) => i >= 0)
    const posSums = Array.from({ length: catCount }, (_, i) =>
      stackIdx.reduce((a, si) => a + Math.max(valueAt(si, i) ?? 0, 0), 0),
    )
    const negSums = Array.from({ length: catCount }, (_, i) =>
      stackIdx.reduce((a, si) => a + Math.min(valueAt(si, i) ?? 0, 0), 0),
    )
    // Overlaid line series on the secondary axis don't feed into the primary range
    const overlayVals = model.series.filter((s) => !isStackSer(s) && !onSecAxis(s)).flatMap(numVals)
    dataMax = arrayMax(overlayVals, arrayMax(posSums, 0))
    dataMin = arrayMin(overlayVals, arrayMin(negSums, 0))
  } else if (areaStacked) {
    // only the areas pile up: the other series are measured as they are
    const isArea = (s: (typeof model.series)[number]) => serKind(s) === 'area' && !onSecAxis(s)
    const sums = (pick: (v: number) => number) =>
      Array.from({ length: catCount }, (_, i) =>
        model.series.reduce((a, s) => a + (isArea(s) ? pick(s.values[i] ?? 0) : 0), 0),
      )
    const others = model.series.filter((s) => !isArea(s) && !onSecAxis(s)).flatMap(numVals)
    dataMax = arrayMax(
      others,
      arrayMax(
        sums((v) => Math.max(v, 0)),
        0,
      ),
    )
    dataMin = arrayMin(
      others,
      arrayMin(
        sums((v) => Math.min(v, 0)),
        0,
      ),
    )
  } else {
    dataMax = arrayMax(priVals, 0)
    dataMin = arrayMin(priVals, 0)
  }
  // Percent stacked: the value axis is exactly 0-100% (−100% with negative stacks)
  if (grouping === 'percentStacked') {
    dataMax = 100
    dataMin = dataMin < 0 ? -100 : 0
  }
  // ── Layout frame ────────────────────────────────────────────────
  const pad = Math.max(4, box.w * 0.01)
  const legendPos = model.legendPos
  const legendSizePx = ptToPx(
    model.legendPt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const legendBold = !!model.legendBold
  // An edge-positioned legend that left its own band (a "bottom" legend parked top-right)
  // reserves no row: PowerPoint keeps the plot where the auto layout put it
  const lay0 = model.legendLayout
  const legendLeftBand =
    lay0?.yMode === 'edge' && lay0.y !== undefined && lay0.y > 0.5 !== (legendPos === 'b')
  const legendItems = model.series.some((s) => s.name) ? model.series.map((s) => s.name ?? '') : []
  const legendKeyW = model.series.some((ser) => serKind(ser) === 'line')
    ? legendSizePx * 2.25
    : legendSizePx * 0.5
  const legendRowsOf = legendBand(
    lay0
      ? []
      : legendItems.map((t) =>
          metrics.measure(t, {
            fontFamily: chartFont(model),
            fontSizePx: legendSizePx,
            bold: legendBold,
            italic: false,
          }),
        ),
    legendSizePx,
    box.w,
    legendPadPx(vp),
    legendKeyW - legendSizePx * 0.5,
  )
  const legendH =
    (legendPos === 't' || legendPos === 'b') && !model.legendOverlay && !legendLeftBand
      ? legendRowsOf.h
      : 0
  // PowerPoint spaces vertical ticks by the physical axis length (>= ~1.75 label
  // line-heights per interval, python-pptx sheets measured: 385px/32px charts give
  // range 13 -> unit 5 and 33.6 -> 10, while a 569px chart keeps range 4.6 -> 0.5).
  // Large charts stay on the 5-10 interval ratio rule (poi/aspose calibration
  // untouched - the cap only ever makes ticks sparser)
  // In a low frame the unit follows the plot as it stands over level names and the legend:
  // a tick every 1.3em at least (PowerPoint: 18pt, units kept at 1.33em and up, passed
  // over at 1.22em and under; 0 and 10 alone over a two-row legend in a 150pt frame)
  const levelPlotH =
    box.h -
    pad * 2 -
    labelSizePx * 0.6 -
    (legendPos === 't' || legendPos === 'b' ? legendH : 0) -
    (model.catAxis?.hidden || model.catAxis?.tickLblHidden ? 0 : catLabelSizePx * 2.1)
  const maxIntervals = Math.max(
    1,
    Math.min(
      10,
      Math.max(3, Math.floor(box.h / (labelSizePx * 1.75))),
      Math.floor(levelPlotH / (labelSizePx * 1.3)),
    ),
  )
  const logBase = model.valAxis?.logBase
  const { min, max, ticks } = logBase
    ? logTicks(
        arrayMin(priVals.filter((v) => v > 0)),
        dataMax,
        model.valAxis?.min,
        model.valAxis?.max,
        logBase,
      )
    : ppTicks(
        model.valAxis?.min ?? dataMin,
        model.valAxis?.max ?? dataMax,
        model.valAxis?.min == null && grouping !== 'percentStacked',
        model.valAxis?.max == null && grouping !== 'percentStacked',
        false,
        maxIntervals,
        false,
        model.valAxis?.majorUnit,
      )
  // Secondary value axis ticks (right side): range fully independent of the primary (e.g. left axis revenue 0-250, right axis growth% 0-30)
  const sec = secVals.length
    ? ppTicks(
        model.valAxis2?.min ?? arrayMin(secVals, 0),
        model.valAxis2?.max ?? arrayMax(secVals, 0),
        model.valAxis2?.min == null,
        model.valAxis2?.max == null,
        false,
        maxIntervals,
        false,
        model.valAxis2?.majorUnit,
      )
    : undefined

  // Side legends claim their true width (swatch + text at the legend's own size), so
  // the plot area shrinks instead of the legend clipping at the frame edge. Overlay
  // legends keep the same column width for positioning but reserve no plot space.
  const legendColW =
    legendItems.length && (legendPos === 'r' || legendPos === 'l' || legendPos === 'tr')
      ? legendSizePx * 0.5 +
        4 +
        Math.max(
          ...legendItems.map((t) =>
            metrics.measure(t, {
              fontFamily: chartFont(model),
              fontSizePx: legendSizePx,
              bold: legendBold,
              italic: false,
            }),
          ),
          0,
        ) +
        8
      : 0
  const legendW = model.legendOverlay ? 0 : legendColW
  const valHidden = !!model.valAxis?.hidden
  // Tick labels can be off two ways: none = no labels and no reserved space;
  // garbage txPr baseline = space reserved, nothing drawn
  const valLabelsOff =
    valHidden || !!model.valAxis?.tickLblHidden || !!model.valAxis?.tickLblGarbage
  const catLabelsOff =
    !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden || !!model.catAxis?.tickLblGarbage
  const valNoReserve = valHidden || !!model.valAxis?.tickLblHidden
  const catNoReserve = !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden
  // Tick text honors the axis numFmt (e.g. 0.0% percent axes). Percent-stacked values are
  // already normalized to 0-100 internally, so its % suffix bypasses the numFmt ×100.
  const tickLabels = ticks.map((t) =>
    grouping === 'percentStacked'
      ? `${fmtNum(t)}%`
      : model.valAxis?.numFmt
        ? fmtDataLabel(t, model.valAxis.numFmt)
        : logBase
          ? String(t) // PowerPoint prints log-axis powers without grouping (1000, 10000)
          : fmtNum(t),
  )
  // Garbage-baseline labels draw nothing but still reserve a slot the width of the
  // formatted zero (ChartEntities measured: 0.0% at 16pt = the 44px PowerPoint keeps),
  // and the top half-label headroom stays
  const yLabelW = valNoReserve
    ? 0
    : model.valAxis?.tickLblGarbage
      ? measure(fmtDataLabel(0, model.valAxis?.numFmt), labelSizePx) * 1.2
      : arrayMax(
          tickLabels.map((t) => measure(t, labelSizePx)),
          0,
        )
  // Axis titles draw at their own run size/weight; measure and reserve with that style
  const titleSizePxOf = (a: { titleSizePt?: number } | undefined, dflt: number) =>
    a?.titleSizePt ? ptToPx(a.titleSizePt, vp.scale) : dflt
  const measureAxisTitle = (
    a: { title?: string; titleBold?: boolean; titleItalic?: boolean } | undefined,
    sizePx: number,
  ) =>
    metrics.measure(a?.title ?? '', {
      fontFamily: chartFont(model),
      fontSizePx: sizePx,
      bold: !!a?.titleBold,
      italic: !!a?.titleItalic,
    })
  const valTitleSizePx = titleSizePxOf(model.valAxis, labelSizePx)
  // Axis-title placeholder = one title line height + a label-sized gap (reduces to the
  // reference-calibrated ≈2.2 label line heights at the default title size).
  // <c:overlay val="1"/> titles float over the plot and reserve nothing.
  const axisTitleW =
    model.valAxis?.title && !model.valAxis.titleOverlay
      ? valTitleSizePx * 1.2 + labelSizePx * 0.7
      : 0
  // Secondary axis (right): tick label width + optional axis-title placeholder
  const secLabelSizePx = ptToPx(
    model.valAxis2?.labelSizePt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const secTickLabels = sec
    ? sec.ticks.map((t) =>
        model.valAxis2?.numFmt ? fmtDataLabel(t, model.valAxis2.numFmt) : fmtNum(t),
      )
    : []
  const y2LabelW = sec
    ? arrayMax(
        secTickLabels.map((t) => measure(t, secLabelSizePx)),
        0,
      )
    : 0
  const valTitle2SizePx = titleSizePxOf(model.valAxis2, secLabelSizePx)
  const axisTitle2W =
    sec && model.valAxis2?.title && !model.valAxis2.titleOverlay
      ? valTitle2SizePx * 1.2 + secLabelSizePx * 0.7
      : 0

  // Tick-label-to-axis gap (PPT measured 23px at 18pt: outward tick marks + label offset)
  const valLabelGap = valNoReserve ? 6 : labelSizePx * 0.95
  // The value axis sits where it crosses the category axis: at the first category, which
  // a reversed (maxMin) category axis puts on the right; crosses=max flips that again
  const valRight =
    !model.pseudo3D && !sec && !!model.catAxis?.reversed !== (model.valAxis?.crosses === 'max')
  const valSideW = axisTitleW + yLabelW + valLabelGap
  // Data table (c:dTable): one row per series under the category labels, its legend-key
  // column sharing the value-axis gutter (PowerPoint widens the gutter to fit the names);
  // rows measured 2em tall
  const dtSizePx = dt ? ptToPx(dt.sizePt ?? chartTextPt(model), vp.scale) : 0
  const dtRowH = dtSizePx * DT_ROW_EM
  const dtRows = dt ? model.series.length : 0
  const dtKeyW = dt ? dataTableKeyW(model, dt, dtSizePx, measure) : 0
  const plotX = pad + Math.max(valRight ? labelSizePx * 0.7 : valSideW, dtKeyW)
  // Headroom for the top tick label's upper half — whenever label space is reserved
  // (garbage-baseline labels keep the slot even though nothing draws)
  // (a data-table chart drops the frame pad top and bottom, PowerPoint measured)
  const plotY =
    (dt ? 0 : pad) + (legendPos === 't' ? legendH + 4 : 0) + (valNoReserve ? 0 : labelSizePx * 0.6)
  // Right side: no secondary axis → small gap (PowerPoint measured ≈1.5% width); with one, reserve space for tick labels + title
  const plotR =
    box.w -
    pad -
    (sec ? y2LabelW + axisTitle2W + 10 : valRight ? valSideW : labelSizePx * 0.7) -
    legendW
  const nCats = Math.max(model.categories.length, 1)
  const maxCatW = arrayMax(
    cats.map((c) => measureCat(c)),
    1,
  )
  // Category label mode: an explicit txPr rotation wins; otherwise names wrap at their
  // spaces while every word fits the slot, and turn 45° once one does not
  // (PowerPoint thins labels only after that)
  // Explicit c:tickLblSkip thins the labels: crowding decisions (wrap/rotate/reserve)
  // size against the labeled slot, not the raw per-category slot
  const lblSkip = model.catAxis?.tickLblSkip ?? 1
  const heuristicSlotW = (Math.max(plotR - plotX, 10) / nCats) * lblSkip
  const catRotDeg = model.catAxis?.labelRotDeg
  // (PowerPoint measured: four lines of 14pt words in a 360pt frame; on a production deck
  // 18 Japanese categories wrapped 4-7 lines deep, none rotated)
  const catMaxLines = Math.max(
    3,
    Math.floor((box.h * LEVEL_BAND_MAX_FRAC) / (catLabelSizePx * 1.2)),
  )
  const catWrapLines = (slotW: number): string[][] | null => {
    if (model.categories.length < 2 || maxCatW <= slotW * (dt ? 1.05 : 1)) return null
    return levelLabelLines(cats, slotW, catMaxLines, measureCat, !!dt)
  }
  const heuristicWrap = catRotDeg == null ? catWrapLines(heuristicSlotW) : null
  const rotateCats =
    (catRotDeg != null && catRotDeg !== 0) ||
    (catRotDeg == null && !heuristicWrap && model.categories.length > 1 && maxCatW > heuristicSlotW)
  const L = dt ? undefined : model.plotLayout
  // PowerPoint keeps the value-axis labels inside the frame: a manual inner rect that
  // starts closer to the edge than the labels need is pushed right (right edge kept)
  const manualMinX = valRight || valNoReserve ? 0 : yLabelW + valLabelGap
  const manualX = L ? Math.max(L.x * box.w, manualMinX) : 0
  const plotW = L ? Math.max((L.x + L.w) * box.w - manualX, 10) : Math.max(plotR - plotX, 10)
  const hasDepth3d = !!model.pseudo3D && barSeriesIdx.length > 0 && model.kind === 'bar'
  const depth3dOf = (plotH: number) => {
    // Stacked draws one full-slot bar per category, so its width divisor is 1, not the series count
    const barW0 =
      plotW /
      Math.max(model.categories.length, 1) /
      ((stacked ? 1 : Math.max(barSeriesIdx.length, 1)) + (model.gapWidthPct ?? 150) / 100)
    return Math.min(barW0 * 0.8, plotW * 0.06, plotH * 0.15)
  }
  // the file fixes neither the angle nor the interval: PowerPoint picks both, by the axis
  // as it will be drawn (the band is reserved before the plot's height is known)
  const autoCrowd =
    catRotDeg == null && model.catAxis?.tickLblSkip == null && !dt && !model.categoryGroups
  const catTitleSizePx = titleSizePxOf(model.catAxis, catLabelSizePx)
  const catTitleH =
    model.catAxis?.title && !model.catAxis.titleOverlay
      ? catTitleSizePx * 1.2 + catLabelSizePx * 0.4
      : 0
  const catGroupH = model.categoryGroups && !catNoReserve ? catLabelSizePx * 1.5 : 0
  // A turned name reaches no further under its axis than the plot stands over it, and is
  // cut with an ellipsis past that (PowerPoint: 18pt names in frames 90 to 360pt high, with
  // one and two legend rows; production decks: 570px frame → 226px band, with a 3-row
  // table 523px → 190px). Under a plot area the file lays out, 40% of the frame.
  const rotBandMaxAt = (rotCos: number): number =>
    L
      ? box.h * ROT_BAND_MAX_FRAC
      : Math.max(
          (box.h -
            (dt ? 0 : pad) -
            catGroupH -
            catTitleH -
            dtRows * dtRowH -
            (legendPos === 'b' ? legendH : 0) -
            plotY -
            catLabelSizePx * (turnedLabelGapEm(rotCos) + 0.05)) /
            2,
          0,
        )
  const slantedCutW = (skip: number): number =>
    slantedCutWidth(cats, skip, rotBandMaxAt(Math.SQRT1_2), catLabelSizePx, measureCat)
  const crowdMode =
    rotateCats && autoCrowd
      ? crowdedLabelMode(
          plotW - (hasDepth3d ? depth3dOf(Infinity) * 3 : 0),
          nCats,
          catLabelSizePx,
          slantedCutW,
        )
      : null
  const catRotUsed = catRotDeg != null && catRotDeg !== 0 ? catRotDeg : (crowdMode?.rotDeg ?? -45)
  const rotReserve = Math.abs(Math.sin((catRotUsed * Math.PI) / 180))
  const rotReserveCos = Math.abs(Math.cos((catRotUsed * Math.PI) / 180))
  const rotBandMax = rotBandMaxAt(rotReserveCos)
  const turnedLines = (rotDeg: number, slotW: number): string[][] | null =>
    rotDeg === -90
      ? cats.map((c) =>
          turnedLabelLines(c, rotBandMax, Math.floor(slotW / catLinePitch), measureCat),
        )
      : null
  const turnedReserve = turnedLines(catRotUsed, (plotW / nCats) * (crowdMode?.skip ?? lblSkip))
  const cutReserve = (c: string): string[] => [
    truncateToWidth(
      c,
      turnedLabelMaxW(rotBandMax, catLabelSizePx, rotReserve, rotReserveCos),
      measureCat,
    ),
  ]
  const catReserve = rotateCats
    ? Math.min(
        (catRotUsed < 0
          ? turnedReach(turnedReserve ?? cats.map(cutReserve), measureCat)
          : maxCatW) *
          rotReserve +
          catLabelSizePx * rotReserveCos,
        rotBandMax,
      ) +
      catLabelSizePx * (turnedLabelGapEm(rotReserveCos) + 0.05)
    : catLinePitch * (heuristicWrap ? arrayMax(heuristicWrap.map((l) => l.length)) : 1) +
      // table header cells pad their lines more than bare axis labels (PPT measured)
      catLabelSizePx * (dt ? DT_HEADER_PAD_EM : 0.9)
  // Value range spans zero (crosses=autoZero): the category axis and its labels sit at the
  // zero line, so the bottom keeps only the last tick label's half-height (PPT measured)
  // pseudo-3D stages pin the category axis to the plot floor, so their labels keep the bottom reserve
  const catAtZero =
    min < 0 &&
    max > 0 &&
    model.catAxis?.tickLblPos !== 'low' &&
    !catNoReserve &&
    !rotateCats &&
    !dt &&
    !model.categoryGroups &&
    !model.plotLayout &&
    !model.pseudo3D
  // the data table's outline sits on the frame bottom (PowerPoint measured, no pad)
  const plotB =
    box.h -
    (dt ? 0 : pad) -
    (catNoReserve || catAtZero ? 0 : catReserve) -
    (catAtZero ? labelSizePx * 0.6 : 0) -
    catGroupH -
    catTitleH -
    dtRows * dtRowH -
    (legendPos === 'b' ? legendH : 0)
  // PowerPoint lays the plot out automatically once a data table is present (measured:
  // a saved inner layout of 64% frame height drew at 43%, exactly the auto reserve)
  const plot = L
    ? { x: manualX, y: L.y * box.h, w: plotW, h: Math.max(L.h * box.h, 10) }
    : { x: plotX, y: plotY, w: plotW, h: Math.max(plotB - plotY, 0) }

  // 3D bar charts (default right-angle axes): PowerPoint draws bars on a front plane
  // and gridlines/ticks on a back wall shifted (+d, -d) from it — both walls the same
  // size, the front floor flush with the stage bottom. d measured against PowerPoint
  // (workarea deck, bar3D 21 cats): ~0.8x one bar width. `plot` becomes the front plane.
  let depth3d = 0
  if (hasDepth3d) {
    depth3d = depth3dOf(plot.h)
    // Bars sit at the mid-depth of the 3D box: one full d right of the stage left edge
    plot.x += depth3d
    plot.y += depth3d
    plot.w -= depth3d * 3
    plot.h -= depth3d
  }

  // c:orientation maxMin flips the mapping (max at the bottom)
  const rev = !!model.valAxis?.reversed
  const yOf = (v: number) => {
    // log axis: values at or below zero have no position, they sit on the axis floor
    const f = logBase
      ? (Math.log(Math.max(v, min)) - Math.log(min)) / (Math.log(max) - Math.log(min) || 1)
      : (v - min) / (max - min || 1)
    return plot.y + plot.h * (rev ? f : 1 - f)
  }
  // Secondary axis mapping: same plot-area height, independent range
  const rev2 = !!model.valAxis2?.reversed
  const yOf2 = (v: number) => {
    const f = (v - (sec?.min ?? 0)) / ((sec?.max ?? 1) - (sec?.min ?? 0) || 1)
    return plot.y + plot.h * (rev2 ? f : 1 - f)
  }

  // ── Plot-area fill/border + gridlines + tick labels + axes (back wall for 3D: +d, -d) ──
  if (model.plotFill || model.plotBorder) {
    node.plotRect = {
      x: plot.x + depth3d * 0.5,
      y: plot.y - depth3d,
      w: plot.w,
      h: plot.h,
      ...(model.plotBorder
        ? {
            borderColor: model.plotBorder.color,
            borderWidthPx: Math.max(emuToPx(model.plotBorder.widthEmu, vp.scale), 0.75),
          }
        : {}),
    }
  }
  const gridColor = majorGridColor(model.valAxis, model)
  const gridW = model.valAxis?.gridWidthEmu
    ? Math.max(emuToPx(model.valAxis.gridWidthEmu, vp.scale), 0.75)
    : undefined
  // Minor subdivision: explicit c:minorUnit, else PowerPoint's default 5 per major gap
  const minorColor = minorGridColor(model.valAxis, model)
  const minorW = model.valAxis?.minorGridWidthEmu
    ? Math.max(emuToPx(model.valAxis.minorGridWidthEmu, vp.scale), 0.75)
    : undefined
  const majorStep = ticks.length > 1 ? Math.abs(ticks[1]! - ticks[0]!) : 1
  // c:minorUnit is an absolute interval; without one PowerPoint subdivides each major gap in 5.
  // Degenerate dense units (hundreds of lines) fall back to the default subdivision.
  const explicitMinor =
    model.valAxis?.minorUnit && (max - min) / model.valAxis.minorUnit <= 200
      ? model.valAxis.minorUnit
      : undefined
  const minorStep = explicitMinor ?? majorStep / 5
  const gxa = plot.x + depth3d * 0.5
  // Minors run over the whole axis range (an explicit max needn't be a major multiple)
  // but never on the range ends themselves or on a major line (PPT skips those)
  if (minorColor) {
    const onMajor = (v: number) => {
      const r = Math.abs(v - min) % majorStep
      return Math.min(r, majorStep - r) < minorStep * 1e-3
    }
    const minors: number[] = []
    if (logBase) minors.push(...logMinors(min, max, logBase))
    else
      for (let k = 1; min + k * minorStep <= max - minorStep * 1e-6; k++) {
        const v = min + k * minorStep
        if (!onMajor(v)) minors.push(v)
      }
    for (const v of minors) {
      const my = yOf(v) - depth3d
      node.gridLines.push({
        x1: gxa,
        y1: my,
        x2: gxa + plot.w,
        y2: my,
        color: minorColor,
        ...(minorW ? { widthPx: minorW } : {}),
      })
    }
  }
  // Majors draw at every tick (the category-axis line overdraws the one at its crossing)
  for (let i = 0; i < ticks.length; i++) {
    const t = ticks[i]!
    const y = yOf(t) - depth3d
    if (gridColor) {
      node.gridLines.push({
        x1: gxa,
        y1: y,
        x2: gxa + plot.w,
        y2: y,
        color: gridColor,
        ...(model.valAxis?.gridDash
          ? { dash: dashArray(model.valAxis?.gridDashVal, gridW ?? 1) }
          : {}),
        ...(gridW ? { widthPx: gridW } : {}),
      })
    }
    if (valLabelsOff) continue
    const text = tickLabels[i]!
    node.labels.push({
      text,
      x: valRight
        ? plot.x + plot.w + valLabelGap
        : plot.x + depth3d * 0.5 - valLabelGap - measure(text, labelSizePx),
      y: y - labelSizePx * 0.55,
      fontSizePx: labelSizePx,
      color: labelColor,
      ...(model.valAxis?.labelBold ? { bold: true } : {}),
    })
  }
  const axisColor = model.valAxis?.lineColor ?? model.catAxis?.lineColor ?? '#888888'
  const axisW = Math.max(1, ptToPx(1, vp.scale))
  // x axis at the category-axis crossing (autoZero clamped into the range; 3D stages
  // keep it on the front floor edge) + y axis (left, on the back wall; skipped when deleted)
  const crossY = depth3d ? plot.y + plot.h : yOf(Math.min(Math.max(0, min), max))
  const catLine = axisLineDrawn(model.catAxis)
  if (catLine)
    node.axisLines.push({
      x1: plot.x,
      y1: crossY,
      x2: plot.x + plot.w,
      y2: crossY,
      color: axisColor,
      widthPx: axisW,
    })
  const valAxisX = valRight ? plot.x + plot.w : plot.x + depth3d * 0.5
  const tickLen = majorTickLen(vp.scale)
  if (axisLineDrawn(model.valAxis)) {
    node.axisLines.push({
      x1: valAxisX,
      y1: plot.y - depth3d,
      x2: valAxisX,
      y2: plot.y - depth3d + plot.h,
      color: axisColor,
      widthPx: axisW,
    })
    if (model.valAxis?.majorTickOut)
      for (const t of ticks) {
        const y = yOf(t) - depth3d
        const x2 = valAxisX + (valRight ? tickLen : -tickLen)
        node.axisLines.push({ x1: valAxisX, y1: y, x2, y2: y, color: axisColor, widthPx: axisW })
      }
  }

  // Secondary value axis (right): axis line + independent tick labels; gridlines are drawn for the primary only, so two grids don't fight
  if (sec) {
    const secLabelColor = model.valAxis2?.labelColor ?? labelColor
    if (!model.valAxis2?.lineHidden)
      node.axisLines.push({
        x1: plot.x + plot.w,
        y1: plot.y,
        x2: plot.x + plot.w,
        y2: plot.y + plot.h,
        color: model.valAxis2?.lineColor ?? axisColor,
        widthPx: axisW,
      })
    sec.ticks.forEach((t, i) => {
      node.labels.push({
        text: secTickLabels[i]!,
        x: plot.x + plot.w + 6,
        y: yOf2(t) - secLabelSizePx * 0.55,
        fontSizePx: secLabelSizePx,
        color: secLabelColor,
      })
    })
    // Secondary axis title (vertical on the right, 90° clockwise)
    if (model.valAxis2?.title) {
      const a = model.valAxis2
      const sz = valTitle2SizePx
      const tw = measureAxisTitle(a, sz)
      node.labels.push({
        text: a.title!,
        x: box.w - pad,
        y: plot.y + plot.h / 2 - tw / 2,
        fontSizePx: sz,
        color: a.titleColor ?? secLabelColor,
        ...(a.titleBold ? { bold: true } : {}),
        ...(a.titleItalic ? { italic: true } : {}),
        rotationDeg: 90,
      })
    }
  }

  // Category-axis title (horizontal, centered under the category labels)
  if (model.catAxis?.title) {
    const a = model.catAxis
    const sz = catTitleSizePx
    const tw = measureAxisTitle(a, sz)
    node.labels.push({
      text: a.title!,
      x: plot.x + (plot.w - tw) / 2,
      // Sits above a bottom legend (both were subtracted from the plot height)
      y: box.h - pad - (legendPos === 'b' ? legendH : 0) - sz * 1.2,
      fontSizePx: sz,
      color: a.titleColor ?? a.labelColor ?? labelColor,
      ...(a.titleBold ? { bold: true } : {}),
      ...(a.titleItalic ? { italic: true } : {}),
    })
  }
  // Value-axis title (vertical, 90° counterclockwise; Konva rotates around the top-left)
  if (model.valAxis?.title) {
    const a = model.valAxis
    const sz = valTitleSizePx
    const tw = measureAxisTitle(a, sz)
    node.labels.push({
      text: a.title!,
      x: valRight ? box.w - pad - legendW - sz * 1.2 : pad,
      y: plot.y + plot.h / 2 + tw / 2,
      fontSizePx: sz,
      color: a.titleColor ?? labelColor,
      ...(a.titleBold ? { bold: true } : {}),
      ...(a.titleItalic ? { italic: true } : {}),
      rotationDeg: -90,
    })
  }

  // ── Category labels (all shown: horizontal, wrapped horizontal, or rotated when crowded) ──
  const n = Math.max(model.categories.length, 1)
  const slotW = plot.w / n
  // category tick marks stand at the slot boundaries, below the axis line
  if (model.catAxis?.majorTickOut && catLine)
    for (let k = 0; k <= n; k++) {
      const x = plot.x + k * slotW
      node.axisLines.push({
        x1: x,
        y1: crossY,
        x2: x,
        y2: crossY + tickLen,
        color: axisColor,
        widthPx: axisW,
      })
    }
  // c:orientation maxMin on the category axis flips the category order (first slot on the right)
  const catSlot = model.catAxis?.reversed ? (i: number) => n - 1 - i : (i: number) => i
  // Category-axis vertical gridlines: majors at slot boundaries, minors at slot midpoints
  const catGrid = majorGridColor(model.catAxis, model)
  const catMinor = minorGridColor(model.catAxis, model)
  if (catGrid || catMinor) {
    const catW = model.catAxis?.gridWidthEmu
      ? Math.max(emuToPx(model.catAxis.gridWidthEmu, vp.scale), 0.75)
      : undefined
    const catMinorW = model.catAxis?.minorGridWidthEmu
      ? Math.max(emuToPx(model.catAxis.minorGridWidthEmu, vp.scale), 0.75)
      : undefined
    const gy = plot.y - depth3d
    // c:tickMarkSkip: ticks (and their gridlines) land every Nth slot boundary only —
    // dense axes (1400+ samples) otherwise flood the plot with one hairline per category
    const markSkip = model.catAxis?.tickMarkSkip ?? 1
    for (let i = 0; i <= n; i += markSkip) {
      const gx = plot.x + depth3d * 0.5 + i * slotW
      if (catGrid && i > 0) {
        node.gridLines.push({
          x1: gx,
          y1: gy,
          x2: gx,
          y2: gy + plot.h,
          color: catGrid,
          ...(model.catAxis?.gridDash
            ? { dash: dashArray(model.catAxis?.gridDashVal, catW ?? 1) }
            : {}),
          ...(catW ? { widthPx: catW } : {}),
        })
      }
      if (catMinor && i < n) {
        node.gridLines.push({
          x1: gx + slotW / 2,
          y1: gy,
          x2: gx + slotW / 2,
          y2: gy + plot.h,
          color: catMinor,
          ...(catMinorW ? { widthPx: catMinorW } : {}),
        })
      }
    }
  }
  const catBold = model.catAxis?.labelBold ? { bold: true as const } : {}
  // Re-derive the mode from the final plot width (a manual plot layout can differ from the
  // heuristic frame); the labeled slot spans lblSkip raw slots
  const drawWrap = catRotDeg == null ? catWrapLines(slotW * lblSkip) : null
  const drawRotate =
    (catRotDeg != null && catRotDeg !== 0) ||
    (catRotDeg == null && !drawWrap && model.categories.length > 1 && maxCatW > slotW * lblSkip)
  const drawMode =
    drawRotate && autoCrowd ? crowdedLabelMode(plot.w, n, catLabelSizePx, slantedCutW) : null
  const drawRot = drawMode?.rotDeg ?? catRotUsed
  const rotCos = Math.cos((Math.abs(drawRot) * Math.PI) / 180)
  const rotSin = Math.sin((Math.abs(drawRot) * Math.PI) / 180)
  const drawTurned = drawRotate ? turnedLines(drawRot, slotW * (drawMode?.skip ?? lblSkip)) : null
  // Labels hang off the category axis (the zero line when the range spans it, the plot
  // bottom otherwise) with a 0.75em tick gap, on the side away from positive values
  const catLabelBase = catAtZero ? crossY : plot.y + plot.h
  if (!catLabelsOff)
    cats.forEach((cat0, i) => {
      if (i % (drawMode?.skip ?? lblSkip)) return
      const cx = plot.x + (catSlot(i) + 0.5) * slotW
      const catSpc = catSpcPx ? { letterSpacingPx: catSpcPx } : {}
      if (drawRotate) {
        // Rotation is about the text's origin (left end). Negative angles slant up-right:
        // place the origin down-left so the right end lands just below the tick. Positive
        // angles slant down-right: the left end itself sits at the tick.
        // over no plot at all a slanted name has no band to be cut to: it is drawn whole
        const whole = !!drawMode && drawRot === -45 && plot.h <= 0 && rotBandMax <= 0
        const maxW = whole ? Infinity : turnedLabelMaxW(rotBandMax, catLabelSizePx, rotSin, rotCos)
        const lines = drawTurned?.[i] ?? [truncateToWidth(cat0, maxW, measureCat)]
        const widths = lines.map(measureCat)
        const longest = arrayMax(widths, 0)
        const neg = drawRot < 0
        const pull = neg ? cutNamePull(lines, measureCat) : 0
        lines.forEach((line, li) => {
          // shorter lines sit centred against the longest, the first line leftmost
          const w = (longest + widths[li]!) / 2 - pull
          const across = (li - (lines.length - 1) / 2) * catLinePitch
          node.labels.push({
            text: line,
            x: (neg ? cx - w * rotCos - catLabelSizePx * 0.5 : cx - catLabelSizePx * 0.5) + across,
            y: plot.y + plot.h + catLabelSizePx * turnedLabelGapEm(rotCos) + (neg ? w * rotSin : 0),
            fontSizePx: catLabelSizePx,
            color: catLabelColor,
            rotationDeg: drawRot,
            ...catBold,
            ...catSpc,
          })
        })
        return
      }
      const lines = drawWrap?.[i] ?? [cat0]
      // data-table header cells center their lines vertically
      const topY = dt
        ? catLabelBase + (catReserve - catLinePitch * lines.length) / 2
        : catAtZero && rev
          ? catLabelBase - catLabelSizePx * (1.75 + 1.2 * (lines.length - 1))
          : catLabelBase + catLabelSizePx * 0.75
      lines.forEach((line, li) => {
        node.labels.push({
          text: line,
          x: cx - measureCat(line) / 2,
          y: topY + li * catLinePitch,
          fontSizePx: catLabelSizePx,
          color: catLabelColor,
          ...catBold,
          ...catSpc,
        })
      })
    })

  // the table stays even when the category labels are hidden (PowerPoint keeps it); its
  // rows start under the label band plus any multi-level group row
  if (dt && dtRows)
    addDataTable(node, model, dt, {
      headerTop: plot.y + plot.h,
      rowsTop: plot.y + plot.h + (catNoReserve ? 0 : catReserve) + catGroupH,
      rowH: dtRowH,
      sizePx: dtSizePx,
      left: plot.x - Math.min(dtKeyW, plot.x - pad),
      plotX: plot.x,
      plotW: plot.w,
      nCols: n,
      colOf: catSlot,
      textColor: dt.textColor ?? catLabelColor,
      measure,
      seriesColor,
      lineWidthPx: Math.max(1.5, ptToPx(2.25, vp.scale)),
    })

  // Multi-level category axis: outer-level group labels centered under their span,
  // with divider ticks between groups (Excel's boxed second row, simplified)
  if (model.categoryGroups && !catLabelsOff) {
    const gy = plot.y + plot.h + catReserve + catLabelSizePx * 0.35
    const nCatsG = Math.max(model.categories.length, 1)
    const slotWG = plot.w / nCatsG
    const revG = !!model.catAxis?.reversed
    model.categoryGroups.forEach((g, gi) => {
      const end = model.categoryGroups![gi + 1]?.start ?? nCatsG
      // maxMin remaps category i to slot n-1-i, so the span [start, end) lands
      // on slots [n-end, n-start) and the divider boundary flips with it
      const lo = revG ? nCatsG - end : g.start
      const hi = revG ? nCatsG - g.start : end
      const cxG = plot.x + ((lo + hi) / 2) * slotWG
      node.labels.push({
        text: g.label,
        x: cxG - measure(g.label, catLabelSizePx) / 2,
        y: gy,
        fontSizePx: catLabelSizePx,
        color: catLabelColor,
      })
      const bx = revG ? nCatsG - g.start : g.start
      if (g.start > 0)
        node.axisLines.push({
          x1: plot.x + bx * slotWG,
          y1: plot.y + plot.h,
          x2: plot.x + bx * slotWG,
          y2: plot.y + plot.h + catReserve + catLabelSizePx * 1.5,
          color: model.catAxis?.lineColor ?? '#888888',
          widthPx: 1,
        })
    })
  }

  // ── Data series (bar series + line/area series can coexist: combo charts) ──
  const dlSize = model.dataLabelPt ? ptToPx(model.dataLabelPt, vp.scale) : labelSizePx * 0.9
  const dlBold = !!model.dataLabelBold
  const dlSpcPx = model.dataLabelSpcPt ? ptToPx(model.dataLabelSpcPt, vp.scale) : 0
  const dlVertical = model.dataLabelRotDeg === -90
  // Data labels (c:dLbls showVal): white centered inside stacked segments, dark gray outside points/bars otherwise
  const dLbl = (
    si: number,
    catIdx: number,
    cx: number,
    y: number,
    v: number,
    inside: boolean,
    // `cx` is the label's left edge instead of its middle
    fromLeft = false,
  ) => {
    if (plot.h < 1 || !(model.series[si]?.dataLabels ?? model.dataLabels)) return
    const text = applyCaps(
      composeDataLabel(model, si, catIdx, fmtDataLabel(v, labelFmt(model, si))),
      model.dataLabelCaps,
    )
    if (!text) return
    // a point's own dLbl txPr (size/color) replaces the series look
    const ov = pointLabelOverride(model, si, catIdx)
    const size = ov?.sizePt ? ptToPx(ov.sizePt, vp.scale) : dlSize
    const w = measure(text, size) + dlSpcPx * text.length
    // bodyPr rot=-90: the label reads bottom-to-top, centered on the bar; callers pass
    // the horizontal text top (1.3em above an outside bar end, 0.55em above the inside center)
    const vert = dlVertical ? rotatedLabelOrigin(cx, y, w, size, inside) : null
    node.labels.push({
      text,
      x: vert ? vert.x : fromLeft ? cx : cx - w / 2,
      y: vert ? vert.y : y,
      ...(vert ? { rotationDeg: -90 } : {}),
      ...(dlSpcPx ? { letterSpacingPx: dlSpcPx } : {}),
      fontSizePx: size,
      color: inside
        ? '#FFFFFF'
        : (ov?.color ?? model.defaultTextColor ?? (dlBold ? '#000000' : '#404040')),
      ...((ov?.text != null ? ov.bold : dlBold) ? { bold: true } : {}),
      ...labelBoxOf(model, si, catIdx, w),
    })
  }
  // A column's label, where its position puts it: in the middle of the column in white, or a
  // little inside or beyond the end its value points to
  const columnLabel = (
    si: number,
    i: number,
    cx: number,
    yTop: number,
    yBot: number,
    tipAbove: boolean,
    v: number,
    stackedBar: boolean,
  ) => {
    const pos = barLabelPos(model, stackedBar)
    const along = barLabelAlong(pos, yTop, yBot, tipAbove, dlSize, dlSize * 0.15, depth3d)
    dLbl(si, i, cx, pos === 'ctr' ? along - dlSize * 0.55 : along, v, pos === 'ctr')
  }
  if (barSeriesIdx.length && stacked) {
    // Stacked columns: one bar per category, series accumulate along the value axis (positive up, negative down)
    const gap = (model.gapWidthPct ?? 150) / 100
    const barW = slotW / (1 + gap)
    for (let i = 0; i < n; i++) {
      const x = plot.x + catSlot(i) * slotW + (slotW - barW) / 2
      let posAcc = 0
      let negAcc = 0
      barSeriesIdx.forEach((si) => {
        const ser = model.series[si]!
        const v = valueAt(si, i)
        if (v == null || v === 0) return
        const color = ser.pointColors?.[i] ?? seriesColor(si)!
        const from = v > 0 ? posAcc : negAcc
        const to = from + v
        if (v > 0) posAcc = to
        else negAcc = to
        // min/max in screen space: a reversed axis flips which value maps higher
        const yTop = Math.min(yOf(from), yOf(to))
        const yBot = Math.max(yOf(from), yOf(to))
        if (ser.noFill) return
        node.bars.push({
          x,
          y: yTop,
          w: barW,
          h: Math.max(yBot - yTop, 0.5),
          color,
          ...pointFill(ser.pointFills?.[i]),
        })
        pickRect(node, si, i, { x, y: yTop, w: barW, h: Math.max(yBot - yTop, 0.5) })
        columnLabel(si, i, x + barW / 2, yTop, yBot, v >= 0 !== rev, ser.values[i]!, true)
      })
    }
  } else if (barSeriesIdx.length) {
    // clustered col: gapWidth is the category-group gap as a percentage of one bar's width;
    // overlap shifts adjacent series by (1-overlap) bar widths (negative = spread apart)
    const gap = (model.gapWidthPct ?? 150) / 100
    const sCount = Math.max(barSeriesIdx.length, 1)
    const ov = Math.max(-1, Math.min(1, (model.overlapPct ?? 0) / 100))
    const barW = slotW / (1 + (1 - ov) * (sCount - 1) + gap)
    const step = barW * (1 - ov)
    const groupW = barW + step * (sCount - 1)
    const base = Math.max(min, 0) // autoZero baseline; when axis min>0, bars start from the axis bottom
    barSeriesIdx.forEach((si, slot) => {
      const ser = model.series[si]!
      const color = seriesColor(si)
      ser.values.forEach((v, i) => {
        if (v == null || i >= n || ser.noFill) return
        const x = plot.x + catSlot(i) * slotW + (slotW - groupW) / 2 + slot * step
        const yTop = Math.min(yOf(v), yOf(base))
        const yBot = Math.max(yOf(v), yOf(base))
        // Explicit per-point colors (c:dPt, varyColors multi-color single-series bars) win over the series color
        node.bars.push({
          x,
          y: yTop,
          w: barW,
          h: Math.max(yBot - yTop, 0.5),
          color: ser.pointColors?.[i] ?? color,
          ...pointFill(ser.pointFills?.[i]),
        })
        pickRect(node, si, i, { x, y: yTop, w: barW, h: Math.max(yBot - yTop, 0.5) })
        // 3D bars: the label clears the box's top face (its back edge rises depth3d above
        // the front top). The outer tip flips with a reversed axis (screen-space edges).
        columnLabel(si, i, x + barW / 2, yTop, yBot, v >= 0 !== rev, v, false)
      })
    })
  }
  {
    const lineW = defaultLineWidthPx(model, vp.scale)
    const markerR = Math.max(2, ptToPx(3, vp.scale))
    // Stacked areas accumulate per category; percentStacked normalizes to column totals
    const areaCum: number[] = new Array(n).fill(0)
    // where the line series pass each category, for drop lines and high-low lines
    const lineYs: number[][] = []
    // and where the tops of the areas do
    const areaYs: number[][] = []
    let areaPicksUnder = 0
    // Pure-line-chart stacking accumulator (see isStackSer)
    const lineCum: number[] = new Array(n).fill(0)
    const areaTotals: number[] = Array.from({ length: n }, (_, i) =>
      model.series.reduce(
        (a, s) => a + (serKind(s) === 'area' ? Math.abs(s.values[i] ?? 0) : 0),
        0,
      ),
    )
    model.series.forEach((ser, si) => {
      const k = serKind(ser)
      if (k === 'bar') return
      // Dual axis: series on the secondary axis map y via the right-axis range
      const secSer = onSecAxis(ser)
      const yOfSer = secSer ? yOf2 : yOf
      const color = seriesColor(si)
      // Stacked area: bands accumulate per category (even for sparse series) and label
      // at the band center; handled before the pts-based path and its length guard
      if (k === 'area' && areaStacked && !secSer) {
        const top: number[] = []
        const bottom: number[] = []
        for (let i = 0; i < n; i++) {
          let v = ser.values[i] ?? 0
          if (areaGrouping === 'percentStacked') v = (v / (areaTotals[i] || 1)) * 100
          const x = plot.x + (catSlot(i) + 0.5) * slotW
          const y0 = yOf(areaCum[i]!)
          bottom.push(x, y0)
          areaCum[i]! += v
          const y1 = yOf(areaCum[i]!)
          top.push(x, y1)
          ;(areaYs[i] ??= []).push(y1)
          if (ser.values[i] != null)
            dLbl(si, i, x, (y0 + y1) / 2 - dlSize * 0.55, ser.values[i]!, true)
        }
        const picksBefore = node.picks?.length ?? 0
        pickArea(
          node,
          si,
          Array.from({ length: n }, (_, i) => ({ x: top[2 * i]!, y: top[2 * i + 1]!, pt: i })),
          Array.from({ length: n }, (_, i) => bottom[2 * i + 1]!),
        )
        // what is drawn under the columns is also picked after them
        if (model.areaUnderBars && node.picks) {
          const own = node.picks.splice(picksBefore)
          node.picks.splice(areaPicksUnder, 0, ...own)
          areaPicksUnder += own.length
        }
        for (let i = bottom.length - 2; i >= 0; i -= 2) top.push(bottom[i]!, bottom[i + 1]!)
        if (model.areaUnderBars) {
          // paths are painted before the bars: the columns of the combo stand in front
          const d = top.reduce((out, v, i) => out + (i % 2 ? `${v} ` : `${i ? 'L' : 'M'}${v} `), '')
          ;(node.paths ??= []).push({ d: `${d}Z`, fill: color })
        } else {
          node.polylines.push({ points: top, color, widthPx: 1, closed: true, fill: color })
        }
        return
      }
      const lineStack = k === 'line' && stacked && !secSer && model.kind === 'line'
      const pts: number[] = []
      const at: PickPoint[] = []
      // a stock series is nothing but its marks, which no fill reaches
      const pickMark = (x: number, y: number, w: number, h: number, pt: number) =>
        (node.picks ??= []).push({ row: si, pt, fill: 'none', x, y: y - h / 2, w, h })
      ser.values.forEach((v, i) => {
        if (v == null || i >= n) return
        const x = plot.x + (catSlot(i) + 0.5) * slotW
        let vv = v
        if (lineStack) {
          vv = lineCum[i]! + (valueAt(si, i) ?? 0)
          lineCum[i] = vv
        }
        const y = yOfSer(vv)
        pts.push(x, y)
        at.push({ x, y, pt: i })
        if (k === 'line' && ser.marker) {
          // a stock close is a tick that starts on the high-low line and runs right
          const tick = ser.markerDot
            ? stockDotTick(ser.markerDot.size, vp.scale)
            : // the `dash` this app wrote for a close before it wrote the dot
              ser.markerDash && model.stock?.appWritten
              ? { lenPx: markerR * 3, widthPx: Math.max(1.5, ptToPx(1.5, vp.scale)) }
              : null
          if (tick)
            node.polylines.push({ points: [x, y, x + tick.lenPx, y], color, widthPx: tick.widthPx })
          else node.markers.push({ x, y, r: markerR, color })
          // picked over the tick's length, on a band a pointer can land on
          if (ser.fromStock && tick)
            pickMark(x, y, tick.lenPx, Math.max(tick.widthPx, markerR * 2), i)
          else if (ser.fromStock) pickMark(x - markerR, y, markerR * 2, markerR * 2, i)
        }
        // c:dLblPos of a line's point: right of it, centred on it, or (unsaid) above it
        const pos =
          k === 'line' ? (pointLabelOverride(model, si, i)?.pos ?? model.dataLabelPos) : undefined
        if (pos === 'r') dLbl(si, i, x + markerR + 4, y - dlSize * 0.55, v, false, true)
        else if (pos === 'ctr') dLbl(si, i, x, y - dlSize * 0.55, v, false)
        else dLbl(si, i, x, y - dlSize * 1.3, v, false)
        if (k === 'line' && !ser.fromStock) (lineYs[i] ??= []).push(y)
        if (k === 'area') (areaYs[i] ??= []).push(y)
      })
      // Stock series never connect points; whiskers/up-down bars are drawn below
      // (overlay line series from a combined c:lineChart keep their connectors)
      if (ser.fromStock) return
      const serLineW = ser.lineWidthPt ? Math.max(1, ptToPx(ser.lineWidthPt, vp.scale)) : lineW
      if (k !== 'area')
        pickLine(node, si, at, {
          line: at.length >= 2,
          widthPx: serLineW,
          markerR: ser.marker ? markerR : 0,
        })
      if (pts.length < 4) return
      if (k === 'area') {
        // Area chart: the polyline closes to the zero baseline (clamped to the axis when out of range), solid fill
        const sMin = secSer ? sec!.min : min
        const sMax = secSer ? sec!.max : max
        const baseY = yOfSer(Math.min(Math.max(0, sMin), sMax))
        pickArea(
          node,
          si,
          at,
          at.map(() => baseY),
        )
        node.polylines.push({
          points: [pts[0]!, baseY, ...pts, pts[pts.length - 2]!, baseY],
          color,
          widthPx: 1,
          closed: true,
          fill: color,
        })
      } else {
        const w = serLineW
        node.polylines.push({
          points: pts,
          color,
          widthPx: w,
          ...(ser.smooth ? { smooth: true } : {}),
          ...(ser.dash ? { dash: dashArray(ser.dash, w) } : {}),
        })
      }
    })
    // c:dropLines: from each category's highest point to the category axis, wherever the
    // value axis puts it; c:hiLowLines: from its highest to its lowest point
    // an area's drop lines lie over its fills, so they are drawn after them
    if (model.dropLines && model.kind === 'area') {
      const widthPx = Math.max(1, ptToPx(0.75, vp.scale))
      areaYs.forEach((ys, i) => {
        if (!ys?.length) return
        const x = plot.x + (catSlot(i) + 0.5) * slotW
        const top = Math.min(...ys)
        if (top !== crossY)
          node.polylines.push({
            points: [x, Math.min(top, crossY), x, Math.max(top, crossY)],
            color: '#000000',
            widthPx,
          })
      })
    }
    if (model.dropLines || model.hiLowLines) {
      const widthPx = Math.max(1, ptToPx(0.75, vp.scale))
      lineYs.forEach((ys, i) => {
        if (!ys?.length) return
        const x = plot.x + (catSlot(i) + 0.5) * slotW
        const top = Math.min(...ys)
        const to = model.dropLines ? crossY : Math.max(...ys)
        if (to !== top)
          node.axisLines.push({
            x1: x,
            y1: Math.min(top, to),
            x2: x,
            y2: Math.max(top, to),
            color: '#000000',
            widthPx,
          })
      })
    }
  }

  // ── Stock whiskers / up-down bars ────────────────────────────────
  if (model.stock) {
    const stockSers = model.series.filter((s) => s.fromStock)
    // Volume-OHLC combos put prices on the secondary axis — map through the stock series' own axis
    const yOfS = stockSers[0] && onSecAxis(stockSers[0]) ? yOf2 : yOf
    // Roles by document order: OHLC with 4+ series, HLC with 3, HL with 2
    const openSer = stockSers.length >= 4 ? stockSers[0] : undefined
    const closeSer = stockSers.length >= 3 ? stockSers[stockSers.length - 1] : undefined
    const lineWidth = Math.max(1, ptToPx(1, vp.scale))
    const widthOf = (line: { widthPt?: number } | undefined) =>
      line?.widthPt ? Math.max(0.5, ptToPx(line.widthPt, vp.scale)) : lineWidth
    const { hiLowLine, upBar, downBar } = model.stock
    const barW = slotW / (1 + (model.stock.gapWidthPct ?? 150) / 100)
    for (let i = 0; i < n; i++) {
      const vals = stockSers.map((s) => s.values[i]).filter((v): v is number => v != null)
      if (vals.length < 2) continue
      const x = plot.x + (catSlot(i) + 0.5) * slotW
      if (model.stock.hiLowLines) {
        node.axisLines.push({
          x1: x,
          y1: yOfS(arrayMax(vals)),
          x2: x,
          y2: yOfS(arrayMin(vals)),
          color: hiLowLine?.color ?? '#000000',
          widthPx: widthOf(hiLowLine),
        })
      }
      const open = openSer?.values[i]
      const close = closeSer?.values[i]
      if (model.stock.upDownBars && open != null && close != null && open !== close) {
        const y1 = yOfS(Math.max(open, close))
        const y2 = yOfS(Math.min(open, close))
        const bar = close >= open ? upBar : downBar
        node.polylines.push({
          points: [x - barW / 2, y1, x + barW / 2, y1, x + barW / 2, y2, x - barW / 2, y2],
          color: bar?.line?.color ?? '#000000',
          widthPx: widthOf(bar?.line),
          closed: true,
          fill: bar?.fill ?? (close >= open ? '#FFFFFF' : '#404040'),
        })
      }
    }
  }

  // a frame its legend and labels fill keeps the axes and plots nothing (PowerPoint measured)
  if (plot.h < 1) {
    node.bars = []
    node.polylines = []
    node.markers = []
    delete node.picks
  }

  // ── Legend ──────────────────────────────────────────────────────
  if (legendPos && model.series.some((s) => s.name)) {
    // PowerPoint legend swatches are ~0.5em squares (measured 10px at 18pt text)
    const sw = legendSizePx * 0.5
    const legendTextStyle: RunStyle = {
      fontFamily: chartFont(model),
      fontSizePx: legendSizePx,
      bold: legendBold,
      italic: false,
    }
    const legendMeasure = (t: string) => metrics.measure(t, legendTextStyle)
    const items = (model.legendOrder ?? model.series.map((_, i) => i)).map((i) => ({
      label: model.series[i]?.name ?? '',
      color: seriesColor(i),
      line: !!model.series[i] && serKind(model.series[i]!) === 'line',
      marker: !!model.series[i]?.marker,
      stock:
        !!model.series[i]?.fromStock && (!!model.stock?.appWritten || !!model.series[i]?.noLine),
      dash: !!model.series[i]?.markerDash,
      dot: model.series[i]?.markerDot,
    }))
    // A line series key is a ~2.25em line segment with its marker (PowerPoint measured 27px at
    // 12px text); every key in that legend takes the same width so the labels align
    const keyW = items.some((it) => it.line) ? legendSizePx * 2.25 : sw
    const itemWs = items.map((it) => keyW + 4 + legendMeasure(it.label) + legendSizePx * 0.5)
    const legendEntry = (x: number, y: number, it: (typeof items)[number]) => {
      if (it.stock) {
        // a stock series has no line of its own: its key is the mark it is drawn with, if any
        const cy = y + legendSizePx * 0.55
        if (it.dot) {
          const tick = stockDotTick(it.dot.size, vp.scale)
          node.polylines.push({
            points: [x + (keyW - tick.lenPx) / 2, cy, x + (keyW + tick.lenPx) / 2, cy],
            color: it.color,
            widthPx: tick.widthPx,
          })
        } else if (it.dash)
          node.polylines.push({
            points: [x + keyW * 0.35, cy, x + keyW * 0.65, cy],
            color: it.color,
            widthPx: Math.max(1.5, ptToPx(1.5, vp.scale)),
          })
        else if (it.marker)
          node.markers.push({ x: x + keyW / 2, y: cy, r: legendSizePx * 0.28, color: it.color })
      } else if (it.line) {
        const cy = y + legendSizePx * 0.55
        node.polylines.push({
          points: [x, cy, x + keyW, cy],
          color: it.color,
          widthPx: Math.max(1.5, ptToPx(2.25, vp.scale)),
        })
        if (it.marker)
          node.markers.push({ x: x + keyW / 2, y: cy, r: legendSizePx * 0.28, color: it.color })
      } else {
        node.swatches.push({
          x,
          y: y + legendSizePx * 0.3,
          w: keyW,
          h: legendSizePx * 0.5,
          color: it.color,
        })
      }
      node.labels.push({
        text: it.label,
        x: x + keyW + 4,
        y,
        fontSizePx: legendSizePx,
        color: model.legendColor ?? labelColor,
        ...(legendBold ? { bold: true } : {}),
      })
    }
    // c:manualLayout nudges the auto position (factor = offset, edge = absolute, fractions of
    // the frame); offsets that would push the legend outside clamp back in (PPT measured)
    const lay = model.legendLayout
    const applyLayout = (autoX: number, autoY: number, blockW: number, blockH: number) => {
      let x = autoX
      let y = autoY
      if (lay?.x !== undefined) x = lay.xMode === 'edge' ? lay.x * box.w : autoX + lay.x * box.w
      if (lay?.y !== undefined) y = lay.yMode === 'edge' ? lay.y * box.h : autoY + lay.y * box.h
      return {
        x: Math.min(Math.max(x, pad), Math.max(box.w - blockW - pad, pad)),
        y: Math.min(Math.max(y, pad), Math.max(box.h - blockH - pad, pad)),
      }
    }
    if ((legendPos === 't' || legendPos === 'b') && legendRowsOf.rows > 1) {
      const top = legendPos === 't' ? pad + titleTopPx : null
      const held = legendRowsHeld(legendRowsOf.rows, legendSizePx, legendPadPx(vp), box.h - pad)
      items.forEach((it, i) => {
        if (Math.floor(i / legendRowsOf.cols) >= held) return
        const at = legendBandSpot(i, legendRowsOf, itemWs, legendSizePx, box, pad, top)
        legendEntry(at.x, at.y, it)
      })
    } else if (legendPos === 't' || legendPos === 'b') {
      const total = itemWs.reduce((a, b) => a + b, 0)
      const autoX = Math.max((box.w - total) / 2, pad)
      const autoY = legendPos === 't' ? pad + titleTopPx : box.h - pad - legendSizePx * 1.2
      const p = applyLayout(autoX, autoY, total, legendSizePx * 1.2)
      let x = p.x
      items.forEach((it, i) => {
        legendEntry(x, p.y, it)
        x += itemWs[i]!
      })
    } else {
      // Right column (l/r laid out vertically centered like PowerPoint, tr pinned at the top);
      // with a secondary axis, shift right to clear its tick labels. Overlay legends sit at
      // the same spot a reserved column would occupy — the plot just extends beneath them.
      const colH = items.length * legendSizePx * 1.5
      const autoY = legendPos === 'tr' ? plot.y : Math.max(plot.y + (plot.h - colH) / 2, pad)
      // Overlay auto-x mirrors what the reserved column's spot would be, including the
      // secondary axis's tick-label/title gutter (plotR would subtract y2LabelW+axisTitle2W+10
      // and the legend sits another 8+…+8 to its right)
      const overlayX = sec
        ? box.w - pad - legendColW + 6
        : valRight
          ? box.w - pad - valSideW - legendColW + 8
          : box.w - pad - labelSizePx * 0.7 - legendColW + 8
      const autoX = model.legendOverlay
        ? Math.max(overlayX, plot.x + 4)
        : plot.x + plot.w + 8 + (sec ? y2LabelW + axisTitle2W + 8 : valRight ? valSideW : 0)
      const p = applyLayout(autoX, autoY, legendColW, colH)
      let y = p.y
      items.forEach((it) => {
        legendEntry(p.x, y, it)
        y += legendSizePx * 1.5
      })
    }
  }

  return node
}

// ── Pie of pie ──────────────────────────────────────────────────────

/**
 * c:ofPieChart: the main pie keeps the leading points plus one "other" slice summing the
 * trailing splitPos points, which the secondary pie (secondPieSize % of the main) breaks
 * out to the right, gapWidth % of its own diameter apart. Both pies reuse the plain pie
 * builder on square sub-layouts; the legend lists every source category.
 */
function buildOfPieNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const ser = model.series[0]
  const of = model.ofPie
  if (!ser || !of) return null
  const n = ser.values.length
  const cut = n - Math.min(Math.max(of.splitPos, 1), Math.max(n - 1, 1))
  const palette = chartPalette(model)
  const colorOf = (i: number) => ser.pointColors?.[i] ?? palette[i % palette.length]!
  const pos = (v: number | null | undefined) => (v != null && v > 0 ? v : 0)
  const secVals = ser.values.slice(cut)
  const other = secVals.reduce<number>((a, v) => a + pos(v), 0)
  const mainVals = [...ser.values.slice(0, cut), other]
  const mainColors = [
    ...ser.values.slice(0, cut).map((_, i) => colorOf(i)),
    palette[n % palette.length]!,
  ]
  const secColors = secVals.map((_, k) => colorOf(cut + k))

  const node = emptyChartNode(id, sourceId, box)
  const labelSizePx = ptToPx(chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const style: RunStyle = {
    fontFamily: chartFont(model),
    fontSizePx: labelSizePx,
    bold: false,
    italic: false,
  }
  const measure = (t: string) => metrics.measure(t, style)
  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)
  const legendPos = model.legendPos
  const items = model.categories.map((label, i) => ({ label, color: colorOf(i) }))
  const sideLegend = legendPos === 'l' || legendPos === 'r' || legendPos === 'tr'
  const legendW = sideLegend
    ? Math.min(
        box.w * 0.4,
        arrayMax(
          items.map((it) => measure(it.label)),
          0,
        ) +
          labelSizePx * 2.2,
      )
    : 0
  const legendRowH = labelSizePx * 1.5
  let plotX = pad
  let plotY = pad
  let plotW = box.w - pad * 2
  let plotH = box.h - pad * 2
  if (legendPos === 'l') {
    plotX += legendW
    plotW -= legendW
  } else if (sideLegend) plotW -= legendW
  else if (legendPos === 't') {
    plotY += legendRowH
    plotH -= legendRowH
  } else if (legendPos === 'b') plotH -= legendRowH

  const k = of.secondPieSize / 100
  const gap = (of.gapWidth / 100) * 2 * k // in main-pie radii
  const r1 = Math.max(Math.min(plotH / 2, plotW / (2 + gap + 2 * k)), 5)
  const r2 = r1 * k
  const x0 = plotX + (plotW - (2 * r1 + gap * r1 + 2 * r2)) / 2
  const cy = plotY + plotH / 2
  const cx1 = x0 + r1
  const cx2 = x0 + 2 * r1 + gap * r1 + r2
  const { ofPie: _of, legendPos: _lp, plotLayout: _pl, pctBase: _pb, ...rest } = model
  const seriesTotal = ser.values.reduce<number>((a, v) => a + pos(v), 0)
  const {
    pointColors: _pc,
    pointNoFill: _pn,
    pointFills: _pf,
    pointLines: _pln,
    pointExplosionPct: _pe,
    explosionPct: _e,
    ...serRest
  } = ser
  const sub = (
    values: Array<number | null>,
    colors: string[],
    categories: string[],
    cx: number,
    r: number,
  ) =>
    buildPieNode(
      id,
      sourceId,
      {
        ...rest,
        categories,
        series: [{ ...serRest, values, pointColors: colors }],
        pctBase: seriesTotal,
        plotLayout: {
          x: (cx - r) / box.w,
          y: (cy - r) / box.h,
          w: (2 * r) / box.w,
          h: (2 * r) / box.h,
        },
      },
      box,
      vp,
      metrics,
    )
  const main = sub(mainVals, mainColors, [...model.categories.slice(0, cut), ''], cx1, r1)
  const sec = sub(secVals, secColors, model.categories.slice(cut), cx2, r2)
  for (const part of [main, sec]) {
    if (!part) continue
    if (part.wedges?.length) (node.wedges ??= []).push(...part.wedges)
    if (part.paths?.length) (node.paths ??= []).push(...part.paths)
    node.labels.push(...part.labels)
  }
  // Connector lines: the "other" slice's edges lead to the secondary pie's top and bottom
  const mainTotal = mainVals.reduce<number>((a, v) => a + pos(v), 0)
  if (other > 0 && mainTotal > 0) {
    const start = -90 + (model.firstSliceAngDeg ?? 0) + ((mainTotal - other) / mainTotal) * 360
    const end = start + (other / mainTotal) * 360
    const at = (deg: number) => {
      const t = (deg * Math.PI) / 180
      return [cx1 + Math.cos(t) * r1, cy + Math.sin(t) * r1]
    }
    node.polylines.push(
      { points: [...at(start), cx2, cy - r2], color: '#A6A6A6', widthPx: 1 },
      { points: [...at(end), cx2, cy + r2], color: '#A6A6A6', widthPx: 1 },
    )
  }
  if (legendPos) {
    const sw = labelSizePx * 0.5
    const entry = (x: number, y: number, it: { label: string; color: string }) => {
      node.swatches.push({
        x,
        y: y + labelSizePx * 0.25,
        w: sw,
        h: labelSizePx * 0.5,
        color: it.color,
      })
      node.labels.push({
        text: it.label,
        x: x + sw + 4,
        y,
        fontSizePx: labelSizePx,
        color: model.legendColor ?? labelColor,
      })
    }
    if (legendPos === 't' || legendPos === 'b') {
      const itemWs = items.map((it) => sw + 4 + measure(it.label) + labelSizePx * 0.5)
      let x = Math.max((box.w - itemWs.reduce((a, b) => a + b, 0)) / 2, pad)
      const y = legendPos === 't' ? pad * 0.5 : box.h - pad * 0.5 - labelSizePx * 1.2
      items.forEach((it, i) => {
        entry(x, y, it)
        x += itemWs[i]!
      })
    } else {
      const x = legendPos === 'l' ? pad : box.w - legendW
      let y = Math.max(cy - (items.length * legendRowH) / 2, pad)
      for (const it of items) {
        entry(x, y, it)
        y += legendRowH
      }
    }
  }
  return node
}

// ── Pie / doughnut charts ──────────────────────────────────────────

function buildPieNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  titleTopPx = 0,
): ChartRenderNode | null {
  // Pie uses the first series; wedge colors prefer per-point colors (c:dPt), default palette by category index
  const ser = model.series[0]
  if (!ser) return null
  if (model.ofPie) return buildOfPieNode(id, sourceId, model, box, vp, metrics)
  const vals = ser.values.map((v) => (v != null && v > 0 ? v : 0))
  const total = vals.reduce((a, b) => a + b, 0)
  if (total <= 0) return null
  // pie-of-pie breakout slices state their share of the whole series, not of the "other" group
  const pctTotal = model.pctBase ?? total

  const node: ChartRenderNode = {
    id,
    type: 'chart',
    box,
    sourceId,
    gridLines: [],
    axisLines: [],
    labels: [],
    bars: [],
    polylines: [],
    markers: [],
    swatches: [],
    wedges: [],
  }

  const labelSizePx = ptToPx(chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const style: RunStyle = {
    fontFamily: chartFont(model),
    fontSizePx: labelSizePx,
    bold: false,
    italic: false,
  }
  const measure = (text: string) => metrics.measure(text, style)
  const palette = chartPalette(model)
  const sliceColor = (i: number) =>
    ser.pointColors?.[i] ??
    (model.varyColors === false ? (ser.color ?? palette[0]!) : palette[i % palette.length]!)
  // Outline-only wedge (dPt noFill): the legend swatch takes the outline color
  const swatchColor = (i: number) =>
    ser.pointNoFill?.[i] ? (ser.pointLines?.[i]?.color ?? sliceColor(i)) : sliceColor(i)
  const wedgeStroke = (i: number): { stroke?: string; strokeWidthPx?: number } => {
    const ln = ser.pointLines?.[i]
    if (!ln) return {}
    if (ln.color === null) return { strokeWidthPx: 0 }
    return {
      stroke: ln.color,
      ...(ln.widthPt != null ? { strokeWidthPx: ptToPx(ln.widthPt, vp.scale) } : {}),
    }
  }
  // Pseudo-3D top faces: same fill/outline semantics as 2D wedges, resolved to path props
  const faceProps = (i: number): { fill: string; stroke?: string; strokeWidthPx?: number } => {
    const st = wedgeStroke(i)
    const fill = ser.pointNoFill?.[i] ? 'transparent' : sliceColor(i)
    if (st.strokeWidthPx === 0) return { fill }
    return {
      fill,
      stroke: st.stroke ?? '#ffffff',
      ...(st.strokeWidthPx != null ? { strokeWidthPx: st.strokeWidthPx } : {}),
    }
  }
  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)

  // Legend space (without a legend, the whole box goes to the pie)
  const legendPos = model.legendPos
  const legendItems = model.categories.map((cat, i) => ({
    label: cat,
    color: swatchColor(i),
  }))
  // Side legend geometry (probe, 10–24pt): swatch 0.55em + 0.25em gap + text + 16px frame
  // margin; rows step 1.2em + 8px (px at 96dpi on a 13.33" slide, hence EMU-scaled)
  const px96 = (n: number) => emuToPx(n * 9525, vp.scale)
  const legendRowH = labelSizePx * 1.2 + px96(8)
  const sw = labelSizePx * 0.55
  const swGap = labelSizePx * 0.25
  let plotW = box.w - pad * 2
  let plotH = box.h - pad * 2
  let plotX = pad
  let plotY = pad
  const sideLegendW =
    legendPos === 'l' || legendPos === 'r' || legendPos === 'tr'
      ? Math.min(
          box.w * 0.4,
          arrayMax(
            legendItems.map((it) => measure(it.label)),
            0,
          ) +
            sw +
            swGap +
            px96(16),
        )
      : 0
  if (legendPos === 'r' || legendPos === 'tr') plotW -= sideLegendW
  else if (legendPos === 'l') {
    plotW -= sideLegendW
    plotX += sideLegendW
  }
  const legendRowsOf = legendBand(
    model.legendLayout ? [] : legendItems.map((it) => measure(it.label)),
    labelSizePx,
    box.w,
    0,
  )
  if (legendPos === 't') {
    plotY += legendRowH * legendRowsOf.rows
    plotH -= legendRowH * legendRowsOf.rows
  } else if (legendPos === 'b') plotH -= legendRowH * legendRowsOf.rows
  // a frame its legend fills draws no pie (PowerPoint measured)
  const noRoom = !model.plotLayout && plotH < 1
  // The deck-authored inner plot rect wins over all the legend-reservation
  // heuristics (same contract as the bar/line builders); the legend then
  // places itself from its own manual layout
  const L = model.plotLayout
  if (L) {
    plotX = L.x * box.w
    plotY = L.y * box.h
    plotW = Math.max(L.w * box.w, 10)
    plotH = Math.max(L.h * box.h, 10)
  }

  // Explosion: slice offset = (explosion/100)·diameter along its mid-angle; the radius
  // shrinks so the exploded footprint stays ≈ the unexploded one (PowerPoint keeps bounds)
  const explAt = (i: number) =>
    Math.max(ser.pointExplosionPct?.[i] ?? ser.explosionPct ?? 0, 0) / 100
  const maxExpl = vals.reduce((m, v, i) => (v > 0 ? Math.max(m, explAt(i)) : m), 0)
  // PowerPoint reserves a constant 4mm ring around the pie regardless of chart size
  // (probe: frames 0.9"–4.5", margin 0.152–0.160" in every case, labels on or off).
  // The ring is frame-relative (pad added back); frame-edge legends keep the clearance
  // by construction, but 'l'/'t' legends sit pad inside the frame — cap so the pie
  // keeps the same gap to their inner edge on large charts (pad > reserve).
  const pieReservePx = emuToPx(144000, vp.scale)
  let pieHalfPx = Math.min(plotW, plotH) / 2 + pad
  if (legendPos === 'l') pieHalfPx = Math.min(pieHalfPx, plotW / 2)
  if (legendPos === 't') pieHalfPx = Math.min(pieHalfPx, plotH / 2)
  // A deck-authored inner rect already IS the pie's bounding area — the frame-
  // relative 4mm ring and pad correction don't apply on top of it
  const outerR = L
    ? Math.max(Math.min(plotW, plotH) / 2, 5) / (1 + 2 * maxExpl)
    : Math.max(pieHalfPx - pieReservePx, 5) / (1 + 2 * maxExpl)
  const cx = plotX + plotW / 2
  const cy = plotY + plotH / 2
  const innerR = (outerR * Math.min(Math.max(model.holePct ?? 0, 0), 90)) / 100

  // A 3-D pie is a solid disc seen through the chart's c:view3D (rotY turns the first slice);
  // its rim and cut faces are painted first, far slices before near ones, then the tops
  const p3d = !!model.pseudo3D && innerR === 0
  const firstDeg =
    -90 + (model.firstSliceAngDeg ?? 0) + (p3d ? resolveView3D('pie', model.view3D).rotY : 0)
  const starts: number[] = []
  vals.reduce((a, v, i) => {
    starts[i] = a
    return a + (v / total) * 360
  }, firstDeg)
  const solid =
    p3d && !noRoom
      ? pieSolid(
          resolveView3D('pie', { rotX: model.rotXDeg, ...model.view3D }),
          vals.map((v, i) => ({
            startDeg: starts[i]!,
            sweepDeg: (v / total) * 360,
            explode: explAt(i),
            ...(ser.pointNoFill?.[i] ? { hollow: true } : {}),
          })),
          { x: plotX, y: plotY, w: plotW, h: plotH },
        )
      : null
  if (solid) {
    node.paths = solid.sides.map((f) => {
      const fill = shade(sliceColor(f.slice), f.shade)
      return { d: polyPath(f.pts), fill, stroke: fill, strokeWidthPx: 0.5 }
    })
    for (const top of solid.tops) {
      node.paths.push({ d: polyPath(top.pts), ...faceProps(top.slice) })
      ;(node.picks ??= []).push({ row: 0, pt: top.slice, poly: top.pts.flat() })
    }
  }

  // Wedges: start at 12 o'clock (Konva rotation 0 = 3 o'clock, hence -90°), clockwise
  vals.forEach((v, i) => {
    if (v <= 0 || noRoom) return
    const angle = starts[i]!
    const sweep = (v / total) * 360
    const mid = ((angle + sweep / 2) * Math.PI) / 180
    const dx = Math.cos(mid) * explAt(i) * 2 * outerR
    const dy = Math.sin(mid) * explAt(i) * 2 * outerR
    const top = solid?.tops.find((t) => t.slice === i)
    if (!solid) {
      node.wedges!.push({
        cx: cx + dx,
        cy: cy + dy,
        outerR,
        innerR,
        startDeg: angle,
        sweepDeg: sweep,
        color: sliceColor(i),
        ...(ser.pointNoFill?.[i] ? { noFill: true } : {}),
        ...wedgeStroke(i),
      })
      ;(node.picks ??= []).push({
        row: 0,
        pt: i,
        cx: cx + dx,
        cy: cy + dy,
        outerR,
        innerR,
        startDeg: angle,
        sweepDeg: sweep,
      })
    }
    if (model.series[0]?.dataLabels ?? model.dataLabels) {
      // At the wedge midline radius: doughnut uses the ring-band midpoint, pie uses 2/3 radius
      const midRad = ((angle + sweep / 2) * Math.PI) / 180
      const r = innerR > 0 ? (innerR + outerR) / 2 : outerR * 0.66
      const pctText = `${Math.round((v / pctTotal) * 100)}%`
      const ov = pointLabelOverride(model, 0, i)
      const showPct = ov ? ov.pct : model.dataLabelsPct || model.dataLabelsValPct
      const showVal = ov ? ov.val : !model.dataLabelsPct
      const fmt = labelFmt(model, 0)
      const valueText = [
        showVal ? (fmt ? fmtDataLabel(v, fmt) : fmtNum(v)) : '',
        showPct ? pctText : '',
      ]
        .filter(Boolean)
        .join(', ')
      const text = composeDataLabel(model, 0, i, valueText)
      const dlPt = ov?.sizePt ?? model.dataLabelPt
      const dlSize = dlPt ? ptToPx(dlPt, vp.scale) : labelSizePx * 0.9
      const dlBold = ov?.text != null ? !!ov.bold : !!model.dataLabelBold
      const dlW = metrics.measure(text, { ...style, fontSizePx: dlSize, bold: dlBold })
      if (text)
        node.labels.push({
          text,
          x: (top ? top.label[0] : cx + dx + Math.cos(midRad) * r) - dlW / 2,
          y: (top ? top.label[1] : cy + dy + Math.sin(midRad) * r) - dlSize * 0.55,
          fontSizePx: dlSize,
          color: ov?.color ?? '#FFFFFF',
          ...(dlBold ? { bold: true } : {}),
          ...labelBoxOf(model, 0, i, dlW),
        })
    }
  })

  // Legend
  if (legendPos) {
    const lay = model.legendLayout
    const rtl = !!model.legendRtl
    const entry = (
      x: number,
      y: number,
      it: { label: string; color: string },
      itemW: number,
      textW: number,
    ) => {
      // RTL entries mirror: swatch at the right edge, text tight against it —
      // itemW's trailing 0.5em stays as the inter-item gap on the left side
      const swX = rtl ? x + itemW - sw : x
      const txX = rtl ? x + itemW - sw - swGap - textW : x + sw + swGap
      node.swatches.push({
        x: swX,
        y: y + labelSizePx * 0.25,
        w: sw,
        h: labelSizePx * 0.5,
        color: it.color,
      })
      node.labels.push({
        text: it.label,
        x: txX,
        y,
        fontSizePx: labelSizePx,
        color: model.legendColor ?? labelColor,
      })
    }
    if (legendPos === 't' || legendPos === 'b') {
      const textWs = legendItems.map((it) => measure(it.label))
      const itemWs = textWs.map((w) => sw + swGap + w + labelSizePx * 0.5)
      const totalW = itemWs.reduce((a, b) => a + b, 0)
      const rect =
        lay?.w !== undefined && lay.x !== undefined && lay.xMode === 'edge'
          ? {
              x: lay.x * box.w,
              y: (lay.y ?? (legendPos === 't' ? 0 : 0.85)) * box.h,
              w: lay.w * box.w,
            }
          : null
      if (rect && totalW > rect.w) {
        // The authored rect cannot fit one row: flow one entry per row, aligned
        // to the reading direction (PowerPoint wraps inside the legend frame)
        const rowH = labelSizePx * 1.5
        legendItems.forEach((it, i) => {
          const w = itemWs[i]!
          // over-wide entries clamp to the rect's left edge instead of spilling out
          const x = rtl ? Math.max(rect.x + rect.w - w, rect.x) : rect.x
          entry(x, rect.y + i * rowH, it, w, textWs[i]!)
        })
      } else if (!rect && legendRowsOf.rows > 1) {
        // rows of the pie's own pitch, the last on the frame's bottom; what stands above
        // the frame is not drawn. A legend that leaves the pie no room keeps the first rows
        // half the frame holds (PowerPoint: one row of four and of twelve, frame 90pt high)
        const colW = arrayMax(itemWs, 0)
        const x0 = Math.max((box.w - colW * legendRowsOf.cols) / 2, pad)
        const rows =
          noRoom && legendPos === 'b'
            ? Math.min(Math.max(Math.floor((box.h * 0.5) / legendRowH), 1), legendRowsOf.rows)
            : legendRowsOf.rows
        const y0 =
          legendPos === 't'
            ? pad * 0.5 + titleTopPx
            : box.h - pad * 0.5 - labelSizePx * 1.2 - (rows - 1) * legendRowH
        legendItems.forEach((it, i) => {
          const row = Math.floor(i / legendRowsOf.cols)
          const y = y0 + row * legendRowH
          if (row < rows && y >= titleTopPx)
            entry(x0 + (i % legendRowsOf.cols) * colW, y, it, itemWs[i]!, textWs[i]!)
        })
      } else {
        let x = rect
          ? rtl
            ? rect.x + rect.w - totalW
            : rect.x
          : Math.max((box.w - totalW) / 2, pad)
        const y = rect
          ? rect.y
          : legendPos === 't'
            ? pad * 0.5 + titleTopPx
            : box.h - pad * 0.5 - labelSizePx * 1.2
        const ordered = rtl ? [...legendItems.keys()].reverse() : [...legendItems.keys()]
        for (const i of ordered) {
          entry(x, y, legendItems[i]!, itemWs[i]!, textWs[i]!)
          x += itemWs[i]!
        }
      }
    } else {
      const x = legendPos === 'l' ? pad : box.w - sideLegendW
      let y = Math.max(cy - (legendItems.length * legendRowH) / 2, pad)
      for (const it of legendItems) {
        node.swatches.push({
          x,
          y: y + labelSizePx * 0.25,
          w: sw,
          h: sw,
          color: it.color,
        })
        node.labels.push({
          text: it.label,
          x: x + sw + swGap,
          y,
          fontSizePx: labelSizePx,
          color: model.legendColor ?? labelColor,
        })
        y += legendRowH
      }
    }
  }

  return node
}

// ── The 3-D stage of bars, lines and areas (c:bar3DChart in every grouping, direction and
//    shape; c:line3DChart; c:area3DChart) ──

/**
 * Columns, horizontal bars, line ribbons and area slabs standing on a stage seen through
 * the chart's c:view3D. Clustered and stacked marks share one depth row; `standard` ones
 * take a row per series, series 1 in front. Value gridlines run over the back wall and on over
 * the wall the value axis stands on.
 */
function buildStage3DNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  // the series of each chart type stand together: one depth row for a clustered or stacked
  // type, a row per series for a `standard` one. Types on the series axis share its rows,
  // lines in front, then bars, then areas; a type off it is laid out over the whole depth
  type StageKind = 'bar' | 'line' | 'area'
  interface StageGroup {
    kind: StageKind
    grouping: string
    stacked: boolean
    percent: boolean
    series: number[]
    rowStart: number
    rows: number
    frameRows: number
    onSerAx: boolean
    gapDepth: number
  }
  const plot3DOf = (k: StageKind) =>
    k === 'area' ? model.area3D : k === 'line' ? model.line3D : model.bar3D
  const groupingOf = (k: StageKind): string =>
    k === 'line'
      ? 'standard'
      : k === 'bar'
        ? (model.grouping ?? 'clustered')
        : ((model.kind === 'area' ? model.grouping : model.areaGrouping) ?? 'standard')
  const groups: StageGroup[] = []
  const newGroup = (kind: StageKind, grouping: string, onSerAx: boolean): StageGroup => {
    const g = {
      kind,
      grouping,
      stacked: grouping === 'stacked' || grouping === 'percentStacked',
      percent: grouping === 'percentStacked',
      series: [],
      rowStart: 0,
      rows: 0,
      frameRows: 0,
      onSerAx,
      gapDepth: Math.max(plot3DOf(kind)?.gapDepthPct ?? 150, 0) / 100,
    }
    groups.push(g)
    return g
  }
  const plots3D = model.plots3D
  if (plots3D && plots3D.reduce((a, p) => a + p.count, 0) === model.series.length) {
    const kinds = new Set(plots3D.map((p) => p.kind))
    let si = 0
    for (const p of plots3D) {
      const own = p.kind === 'line' ? 'standard' : (p.grouping ?? groupingOf(p.kind))
      // columns side by side beside a line or an area stand a row per series, as PowerPoint
      // draws (and saves) them
      const grouping = p.kind === 'bar' && own === 'clustered' && kinds.size > 1 ? 'standard' : own
      const g = newGroup(p.kind, grouping, p.onSerAx)
      for (let k = 0; k < p.count; k++) g.series.push(si++)
    }
  } else
    model.series.forEach((s, si) => {
      const kind = (s.plotKind ?? model.kind) as StageKind
      const g = groups.find((x) => x.kind === kind) ?? newGroup(kind, groupingOf(kind), true)
      g.series.push(si)
    })
  for (const g of groups) g.rows = g.grouping === 'standard' ? g.series.length : 1
  const frontFirst: StageKind[] = ['line', 'bar', 'area']
  const sharing = groups.filter((g) => g.onSerAx)
  const onAxis =
    groups.length > 1
      ? [...sharing].sort((a, b) => frontFirst.indexOf(a.kind) - frontFirst.indexOf(b.kind))
      : sharing
  const axisRows = onAxis.reduce((a, g) => a + g.rows, 0)
  let rows = 0
  for (const g of onAxis) {
    g.rowStart = rows
    g.frameRows = axisRows
    rows += g.rows
  }
  for (const g of groups) {
    if (!g.onSerAx) g.frameRows = g.rows
    rows = Math.max(rows, g.frameRows)
  }
  const groupOf = (si: number) => groups.find((g) => g.series.includes(si)) ?? groups[0]!
  const main = groups.find((g) => g.kind === model.kind) ?? groups[0]!
  const barGroup = groups.find((g) => g.kind === 'bar')
  const stageKind: StageKind = barGroup
    ? 'bar'
    : groups.some((g) => g.kind === 'area')
      ? 'area'
      : 'line'
  const isArea = groups.length === 1 && main.kind === 'area'
  const horizontal = model.kind === 'bar' && model.barDir === 'bar'
  const stacked = main.stacked
  const percent = groups.every((g) => g.percent)
  const view = resolveView3D(stageKind, model.view3D)
  const serAxLabels = groups.some((g) => plot3DOf(g.kind)?.serAxLabels) && axisRows > 1
  const dt = model.dataTable
  const node = emptyChartNode(id, sourceId, box)
  const paths: NonNullable<ChartRenderNode['paths']> = (node.paths = [])

  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  // under a data table the category labels are its header row, in the table's text
  const catLabelSizePx = ptToPx(
    (horizontal ? undefined : dt?.sizePt) ??
      model.catAxis?.labelSizePt ??
      model.valAxis?.labelSizePt ??
      chartTextPt(model),
    vp.scale,
  )
  const catLabelColor =
    (horizontal ? undefined : dt?.textColor) ?? model.catAxis?.labelColor ?? labelColor
  const measure = (text: string, sizePx: number) =>
    metrics.measure(text, {
      fontFamily: chartFont(model),
      fontSizePx: sizePx,
      bold: false,
      italic: false,
    })
  const palette = chartPalette(model)
  // a series with a linear gradient paints its faces with it and stands for its middle colour
  const gradOf = (fill: Fill | undefined): StageGradient | null => {
    if (!fill) return null
    const rf = resolveFill(fill, vp)
    return rf.kind === 'gradient' && !rf.radial && rf.stops.length > 1
      ? { stops: rf.stops, angleDeg: rf.angleDeg }
      : null
  }
  const seriesGrads = model.series.map((s) => gradOf(s.gradFill))
  const seriesColor = (i: number) =>
    model.series[i]?.color ??
    (seriesGrads[i]
      ? gradientColorAt(seriesGrads[i]!, 0.5)
      : palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!)
  /** One face of a solid: its series' gradient cut into bands, or its colour, at `tone` */
  const paintFace = (
    pts: Vec3[],
    tone: number,
    color: string,
    grad: StageGradient | null,
    seam: boolean,
    solid?: Vec3[],
    /** the whole face `pts` is a convex piece of: the gradient runs over all of it */
    whole?: Vec3[],
  ) => {
    const toned = (c: string) => (tone === 1 ? c : shade(c, tone))
    let bands = [{ pts, color }]
    if (grad) {
      const px = (solid ?? whole ?? pts).map(at)
      const xs = px.map((q) => q[0])
      const ys = px.map((q) => q[1])
      const run = Math.hypot(arrayMax(xs) - arrayMin(xs), arrayMax(ys) - arrayMin(ys))
      // the facets of a round side are each cut: fewer bands keep the path count down
      const count = gradientBandCount(grad, run, solid ? 64 : 96)
      bands = gradientBands(pts, cam, grad, count, solid, whole)
    }
    for (const band of bands) {
      const fill = toned(band.color)
      paths.push({
        d: polyPath(band.pts.map(at)),
        fill,
        // bands and round sides meet edge to edge: a hairline closes the seam, and bands
        // a couple of px thin need a whole px of it or the seams read as a grid
        ...(seam || grad ? { stroke: fill, strokeWidthPx: 1 } : {}),
      })
    }
  }

  const allVals = model.series.flatMap((s) => s.values.filter((v): v is number => v != null))
  if (!allVals.length) return null
  const nCats = arrayMax(
    model.series.map((s) => s.values.length),
    Math.max(model.categories.length, 1),
  )
  // a type's shares and stacks are of its own series
  const absTotals = new Map(
    groups.map((g) => [
      g,
      Array.from({ length: nCats }, (_, i) =>
        g.series.reduce((a, si) => a + Math.abs(model.series[si]!.values[i] ?? 0), 0),
      ),
    ]),
  )
  const valueAt = (si: number, i: number): number | null => {
    const v = model.series[si]?.values[i]
    if (v == null) return null
    const g = groupOf(si)
    return g.percent ? (v / (absTotals.get(g)![i] || 1)) * 100 : v
  }
  const sums = (g: StageGroup, sign: 1 | -1) =>
    Array.from({ length: nCats }, (_, i) =>
      g.series.reduce((a, si) => {
        const v = valueAt(si, i) ?? 0
        return a + (sign > 0 ? Math.max(v, 0) : Math.min(v, 0))
      }, 0),
    )
  const posSumsOf = new Map(groups.map((g) => [g, sums(g, 1)]))
  const negSumsOf = new Map(groups.map((g) => [g, sums(g, -1)]))
  let dataMax = -Infinity
  let dataMin = Infinity
  for (const g of groups) {
    const vals = g.series.flatMap((si) =>
      model.series[si]!.values.filter((v): v is number => v != null),
    )
    let gMax = g.stacked ? arrayMax(posSumsOf.get(g)!, 0) : arrayMax(vals, 0)
    let gMin = g.stacked ? arrayMin(negSumsOf.get(g)!, 0) : arrayMin(vals, 0)
    if (g.percent) {
      gMax = 100
      gMin = gMin < 0 ? -100 : 0
    }
    dataMax = Math.max(dataMax, gMax)
    dataMin = Math.min(dataMin, gMin)
  }
  // the points of an area stand on the category ticks, bars and ribbons between them
  const slots = isArea ? Math.max(nCats - 1, 1) : nCats
  // ── Room: the gutters of the two label rows, the legend and the series names ──
  const pad = Math.max(4, box.w * 0.01)
  const legendPos = model.legendPos
  const legendH =
    legendPos === 't' || legendPos === 'b'
      ? seriesLegendBand(model, labelSizePx, measure, box.w, legendPadPx(vp)).h
      : 0
  const valLabelsOff =
    !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden || !!model.valAxis?.tickLblGarbage
  const valNoReserve = !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden
  const catLabelsOff =
    !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden || !!model.catAxis?.tickLblGarbage
  const cats = displayCategories(model)
  const catW = catLabelsOff
    ? 0
    : Math.min(
        arrayMax(
          cats.map((c) => measure(c, catLabelSizePx)),
          0,
        ),
        box.w * 0.35,
      )
  const legendW =
    legendPos === 'r' || legendPos === 'l' || legendPos === 'tr'
      ? labelSizePx +
        arrayMax(
          model.series.map((s) => measure(s.name ?? '', labelSizePx)),
          0,
        ) +
        12
      : 0
  const serAxW = serAxLabels
    ? (arrayMax(
        model.series.map((s) => measure(s.name ?? '', catLabelSizePx)),
        0,
      ) +
        8) /
      2
    : 0
  // ── Stage: its depth follows the bars' (or the ribbons') depth, one row per series
  //    where the series stand behind one another ──
  const gapW = (model.gapWidthPct ?? 150) / 100
  const L = model.plotLayout
  const fit =
    STAGE_FIT[
      L
        ? 'manual'
        : stageKind === 'area'
          ? 'area'
          : stageKind === 'line'
            ? 'line'
            : horizontal
              ? 'hbar'
              : view.rAngAx
                ? 'barRightAngle'
                : 'bar'
    ]
  const barsPerSlot = barGroup?.grouping === 'clustered' ? barGroup.series.length : 1
  // a horizontal bar's thickness lies along the stage's height, which the fit decides
  const catLenPerW = horizontal
    ? view.hPct != null
      ? view.hPct / 100
      : (box.h * fit.hFill) / (box.w * fit.wFill)
    : 1
  const depthPerW =
    stageKind !== 'bar'
      ? Math.min(
          Math.max(
            ((isArea ? AREA_SLAB : LINE_RIBBON).rowPerSlot / slots) * (view.depthPct / 100) * rows,
            LINE_RIBBON.minDepth,
          ),
          LINE_RIBBON.maxDepth,
        )
      : (catLenPerW / nCats / (barsPerSlot + gapW)) *
        (view.depthPct / 100) *
        (1 + (barGroup?.gapDepth ?? 1.5)) *
        rows
  // Axis titles: the one beside the stage reads bottom to top, the other lies under it
  const sideAxis = horizontal ? model.catAxis : model.valAxis
  const underAxis = horizontal ? model.valAxis : model.catAxis
  const axisTitle = (a: ChartModel['valAxis'], dflt: number) => {
    const sizePx = a?.titleSizePt ? ptToPx(a.titleSizePt, vp.scale) : dflt
    const w = metrics.measure(a?.title ?? '', {
      fontFamily: chartFont(model),
      fontSizePx: sizePx,
      bold: !!a?.titleBold,
      italic: !!a?.titleItalic,
    })
    return { sizePx, w, reserve: a?.title && !a.titleOverlay ? sizePx * 1.2 : 0 }
  }
  const sideTitle = axisTitle(sideAxis, labelSizePx)
  const underTitle = axisTitle(underAxis, catLabelSizePx)
  // the series axis's title stands right of the series names, level with the axis's middle
  const serAxis = serAxLabels ? model.serAxis : undefined
  const serTitle = axisTitle(serAxis, catLabelSizePx)
  const serTitleW = serTitle.reserve ? serTitle.w + serTitle.sizePx * 0.6 : 0
  const sideTitleW = sideTitle.reserve ? sideTitle.reserve + labelSizePx * 0.7 : 0
  const underTitleH = underTitle.reserve ? underTitle.reserve + catLabelSizePx * 0.4 : 0

  // Category labels under a stage wrap at their spaces while every word fits the slot, and
  // turn 45° once one does not, as on a flat chart; c:tickLblSkip thins them
  const lblSkip = Math.max(model.catAxis?.tickLblSkip ?? 1, 1)
  const catRotDeg = model.catAxis?.labelRotDeg
  const measureCat = (text: string) => measure(text, catLabelSizePx)
  const maxCatW = arrayMax(cats.map(measureCat), 0)
  const fixedSides = fit === STAGE_FIT.barRightAngle && !valNoReserve
  const barRoom = fit === STAGE_FIT.hbar && view.rAngAx && !catLabelsOff && !dt
  const nameGap = barRoom ? catLabelSizePx * HBAR_LABEL_GAP_EM : 6
  const valGap = barRoom
    ? nameGap
    : horizontal || valNoReserve
      ? 8
      : labelSizePx * STAGE_VALUE_GAP_EM
  const sideL = fixedSides
    ? ptToPx(STAGE_COLUMN_SIDE_PT.left, vp.scale)
    : barRoom
      ? ptToPx(STAGE_BAR_ROOM.leftPt, vp.scale)
      : pad
  const sideR = fixedSides
    ? ptToPx(STAGE_COLUMN_SIDE_PT.right, vp.scale)
    : barRoom
      ? ptToPx(STAGE_BAR_ROOM.rightPt, vp.scale)
      : pad
  const stageFit = fixedSides
    ? { ...fit, wFill: 1, hFill: 1 }
    : barRoom
      ? { ...fit, wFill: 1, hFill: 1 }
      : fit
  // the width the stage's front edge is about to get: the frame less its gutters, or the
  // plot area the file lays out, less what the depth takes of it
  const roomW = L
    ? Math.max(L.w * box.w, 20)
    : Math.max(
        box.w -
          sideL -
          sideR -
          legendW -
          serAxW -
          serTitleW -
          sideTitleW -
          (valNoReserve ? 0 : measure(fmtNum(dataMax), labelSizePx)) -
          valGap,
        20,
      )
  const stageW = fitStage(view, depthPerW, { x: 0, y: 0, w: roomW, h: box.h / 2 }, stageFit).w
  const labelSlot = (stageW / slots) * lblSkip
  const levelSlot = labelSlot * STAGE_AXIS_FILL
  // a thick floor pushes the category labels down by its thickness
  const floorDrop =
    !horizontal && model.walls?.floor?.fill && model.walls.floor.thicknessPct
      ? model.walls.floor.thicknessPct * WALL_THICKNESS_PER_PCT * stageW
      : 0
  const crowded = !horizontal && !catLabelsOff && nCats > 1
  const catWrap =
    !crowded || catRotDeg != null || maxCatW <= levelSlot
      ? null
      : levelLabelLines(
          cats,
          levelSlot,
          Math.max(3, Math.floor((box.h * LEVEL_BAND_MAX_FRAC) / (catLabelSizePx * 1.2))),
          measureCat,
        )
  const catRotate =
    !horizontal &&
    !catLabelsOff &&
    ((catRotDeg != null && catRotDeg !== 0) ||
      (crowded && catRotDeg == null && !catWrap && maxCatW > levelSlot))
  const dtSizePx = dt ? ptToPx(dt.sizePt ?? chartTextPt(model), vp.scale) : 0
  const dtRowH = dtSizePx * (horizontal ? DT_HBAR_ROW_EM : DT_ROW_EM)
  const dtHeaderH = dt && horizontal ? dtSizePx * DT_HBAR_HEADER_EM : 0
  const dtH = dt ? dtHeaderH + model.series.length * dtRowH : 0
  const rotBandMaxAt = (cos: number): number =>
    L
      ? box.h * ROT_BAND_MAX_FRAC
      : Math.max(
          (box.h -
            pad * 2 -
            (legendPos === 't' ? legendH + 4 : 0) -
            labelSizePx * 0.6 -
            floorDrop -
            underTitleH -
            dtH -
            (legendPos === 'b' ? legendH : 0) -
            catLabelSizePx * (turnedLabelGapEm(cos) + 0.05)) /
            2,
          0,
        )
  const slantedCutW = (skip: number): number =>
    slantedCutWidth(cats, skip, rotBandMaxAt(Math.SQRT1_2), catLabelSizePx, measureCat)
  const crowdMode =
    catRotate && catRotDeg == null && model.catAxis?.tickLblSkip == null && !dt
      ? crowdedLabelMode(
          stageW * STAGE_AXIS_FILL,
          slots,
          catLabelSizePx,
          slantedCutW,
          STAGE_SLANT_FIT,
        )
      : null
  const catRotUsed = catRotDeg != null && catRotDeg !== 0 ? catRotDeg : (crowdMode?.rotDeg ?? -45)
  const rotSin = Math.abs(Math.sin((catRotUsed * Math.PI) / 180))
  const rotCos = Math.abs(Math.cos((catRotUsed * Math.PI) / 180))
  const rotBandMax = rotBandMaxAt(rotCos)
  const catTurned =
    catRotate && catRotUsed === -90
      ? cats.map((c) =>
          turnedLabelLines(
            c,
            rotBandMax,
            Math.floor(((stageW / slots) * (crowdMode?.skip ?? lblSkip)) / (catLabelSizePx * 1.2)),
            measureCat,
          ),
        )
      : null
  const cutName = (c: string): string[] => [
    truncateToWidth(c, turnedLabelMaxW(rotBandMax, catLabelSizePx, rotSin, rotCos), measureCat),
  ]
  const catBandH = catRotate
    ? Math.min(
        (catRotUsed < 0 ? turnedReach(catTurned ?? cats.map(cutName), measureCat) : maxCatW) *
          rotSin +
          catLabelSizePx * rotCos,
        rotBandMax,
      ) +
      catLabelSizePx * (turnedLabelGapEm(rotCos) + 0.05)
    : catLabelSizePx * (1.2 * (catWrap ? arrayMax(catWrap.map((l) => l.length)) : 1) + 0.4)

  // The data table hangs under the stage: its key column shares the left gutter, its rows
  // come under the category labels (under a header row of its own below horizontal bars)
  const dtKeyW = dt ? dataTableKeyW(model, dt, dtSizePx, measure) : 0

  // The value axis is laid out twice or more: its labels size the gutter, the gutter the
  // stage, and a tall stage takes a finer unit as long as the labels keep their distance
  const layout = (unit: number | undefined, oneLine = false) => {
    const level = oneLine || !catRotate
    const bandH = oneLine && (catRotate || catWrap) ? catLabelSizePx * 1.6 : catBandH
    const t = ppTicks(
      model.valAxis?.min ?? dataMin,
      model.valAxis?.max ?? dataMax,
      model.valAxis?.min == null && !percent,
      model.valAxis?.max == null && !percent,
      horizontal,
      undefined,
      true,
      unit,
    )
    const tickLabels = t.ticks.map((v) => (percent ? `${fmtNum(v)}%` : fmtNum(v)))
    const tickW = valNoReserve
      ? 0
      : arrayMax(
          tickLabels.map((label) => measure(label, labelSizePx)),
          0,
        )
    // an area's first column reaches half a slot left of the stage
    const leftGutter = Math.max(
      (horizontal ? catW : tickW) + sideTitleW,
      dt ? dtKeyW + (isArea ? stageW / slots / 2 : 0) : 0,
    )
    const underBars =
      barRoom && !valLabelsOff
        ? labelSizePx * STAGE_BAR_ROOM.underEm + ptToPx(STAGE_BAR_ROOM.underPt, vp.scale) - pad
        : valLabelsOff
          ? 0
          : labelSizePx * 1.6
    const bottomGutter = (horizontal ? underBars : bandH + floorDrop) + underTitleH + dtH
    const roomX = sideL + leftGutter + valGap
    const roomY =
      barRoom && legendPos !== 't'
        ? ptToPx(STAGE_BAR_ROOM.topPt, vp.scale)
        : fixedSides && legendPos !== 't'
          ? ptToPx(STAGE_COLUMN_ROOM.topPt, vp.scale) + labelSizePx * STAGE_COLUMN_ROOM.topEm
          : pad + (legendPos === 't' ? legendH + 4 : 0) + labelSizePx * 0.6
    const under = fixedSides
      ? ptToPx(STAGE_COLUMN_ROOM.underPt, vp.scale) +
        catLabelSizePx * (level ? STAGE_COLUMN_ROOM.underEm : STAGE_COLUMN_ROOM.underTurnedEm)
      : pad
    const left = box.h - under - bottomGutter - (legendPos === 'b' ? legendH : 0) - roomY
    // a plot area the file lays out by hand is the room, whatever the labels need
    const room = L
      ? {
          x: L.x * box.w,
          y: L.y * box.h,
          w: Math.max(L.w * box.w, 20),
          h: Math.max(L.h * box.h, 20),
        }
      : {
          x: roomX,
          y: roomY,
          w: Math.max(box.w - sideR - legendW - serAxW - serTitleW - roomX, 20),
          h: Math.max(left, 20),
        }
    const gone = fixedSides && !L && !dt && left <= 0
    return { ...t, tickLabels, room, gone, stage: fitStage(view, depthPerW, room, stageFit) }
  }
  let laid = layout(model.valAxis?.majorUnit)
  if (!horizontal && model.valAxis?.majorUnit == null) {
    // the unit is set before the names wrap or turn: by the stage one line of level names leaves
    const pitch = labelSizePx * TICK_LABEL_PITCH_EM
    const intervals = (l: typeof laid) => l.ticks.length - 1
    const level = (unit: number) => layout(unit, true)
    let unit = (laid.ticks[1] ?? 0) - (laid.ticks[0] ?? 0)
    // the ladder has a floor: a step that no longer goes down ends the walk
    for (
      let down = ppUnitDown(unit);
      unit > 0 && down < unit && intervals(level(down)) <= MAX_STAGE_INTERVALS;
      down = ppUnitDown(unit)
    )
      unit = down
    for (let pass = 0; pass < 4 && unit > 0; pass++) {
      const l = level(unit)
      if (intervals(l) <= 1 || l.stage.h / intervals(l) >= pitch) break
      unit = ppUnitUp(unit)
    }
    if (unit > 0) laid = layout(unit)
  }
  const { min, max, ticks, tickLabels, room, stage } = laid
  const addLegend = () => {
    const legendYOff =
      legendPos === 'r' || legendPos === 'l'
        ? Math.max((room.h - model.series.length * labelSizePx * 1.5) / 2, 0)
        : 0
    addSeriesLegend(
      node,
      // side by side, horizontal bars are listed bottom to top; stacked, in series order
      horizontal && stacked && model.legendOrder
        ? { ...model, legendOrder: [...model.legendOrder].reverse() }
        : model,
      box,
      { x: room.x, y: room.y + legendYOff, w: box.w - room.x - pad - legendW, h: room.h },
      labelSizePx,
      measure,
      pad,
      seriesColor,
      false,
      legendPadPx(vp),
    )
  }
  // The legend, the names' band and the room over the stage leave it no height: PowerPoint
  // draws no walls and no marks, the ends of the value axis on one spot and the first name
  if (laid.gone) {
    const nameY = Math.min(room.y, box.h - pad - catLabelSizePx * 1.2)
    const y = Math.max(nameY - labelSizePx * 1.2, 0)
    if (!valLabelsOff)
      for (const text of [tickLabels[0]!, tickLabels[tickLabels.length - 1]!])
        node.labels.push({
          text,
          x: room.x - valGap * 0.75 - measure(text, labelSizePx),
          y,
          fontSizePx: labelSizePx,
          color: labelColor,
        })
    if (!catLabelsOff && cats[0])
      node.labels.push({
        text: truncateToWidth(cats[0], 0, measureCat),
        x: room.x,
        y: nameY,
        fontSizePx: catLabelSizePx,
        color: catLabelColor,
      })
    addLegend()
    return node
  }
  const { cam, at } = stage
  const valLen = horizontal ? stage.w : stage.h
  const catLen = horizontal ? stage.h : stage.w
  const vPos = (v: number) => valLen * ((v - min) / (max - min || 1))
  const pt = (cat: number, val: number, z: number): Vec3 =>
    horizontal ? [val, cat, z] : [cat, val, z]
  const slot = catLen / slots
  const reversed = !!model.catAxis?.reversed
  const catPos = (i: number) => {
    const k = reversed ? nCats - 1 - i : i
    return isArea ? (nCats > 1 ? k * slot : catLen / 2) : (k + 0.5) * slot
  }

  // ── Walls: the one behind the marks, the one beside them and the floor. A wall with a
  //    fill or a line of its own is painted, and the gridlines then lie over it ──
  const looking = cam.viewAt([stage.w / 2, stage.h / 2, stage.d / 2])
  const sideX = looking[0] <= 0 ? 0 : stage.w
  const footY = looking[1] <= 0 ? 0 : stage.h
  const { w: W, h: H, d: D } = stage
  // horizontal bars stand on the upright wall: that one is their floor
  const wallAt = {
    back: [
      [0, 0, D],
      [W, 0, D],
      [W, H, D],
      [0, H, D],
    ] as Vec3[],
    upright: [
      [sideX, 0, 0],
      [sideX, 0, D],
      [sideX, H, D],
      [sideX, H, 0],
    ] as Vec3[],
    level: [
      [0, footY, 0],
      [W, footY, 0],
      [W, footY, D],
      [0, footY, D],
    ] as Vec3[],
  }
  const painted: Array<[ChartWall | undefined, Vec3[]]> = [
    [model.walls?.back, wallAt.back],
    [horizontal ? model.walls?.floor : model.walls?.side, wallAt.upright],
    [horizontal ? model.walls?.side : model.walls?.floor, wallAt.level],
  ]
  const wallsPainted = painted.some(([wall]) => wall?.fill || wall?.line)
  for (const [wall, quad] of painted) {
    if (!wall?.fill && !wall?.line) continue
    paths.push({
      d: polyPath(quad.map(at)),
      fill: wall.fill ?? 'transparent',
      ...(wall.line ? { stroke: wall.line, strokeWidthPx: 1 } : {}),
    })
  }
  // a floor with a thickness is a slab: its front edge and the edge away from the side wall
  const floorStyle = horizontal ? undefined : model.walls?.floor
  const slab = floorStyle?.fill && floorStyle.thicknessPct && footY === 0
  // the category labels hang under the slab
  const t = slab ? floorStyle.thicknessPct! * WALL_THICKNESS_PER_PCT * W : 0
  if (slab) {
    const farX = W - sideX
    for (const [quad, tone] of [
      [
        [
          [0, 0, 0],
          [W, 0, 0],
          [W, -t, 0],
          [0, -t, 0],
        ] as Vec3[],
        FACE_SHADE.top,
      ],
      [
        [
          [farX, 0, 0],
          [farX, 0, D],
          [farX, -t, D],
          [farX, -t, 0],
        ] as Vec3[],
        farX ? FACE_SHADE.right : FACE_SHADE.left,
      ],
    ] as const)
      paths.push({ d: polyPath(quad.map(at)), fill: shade(floorStyle!.fill!, tone) })
  }
  const gridColor = majorGridColor(model.valAxis, model)
  const wall = (a: Vec3, b: Vec3, color: string) => {
    const [x1, y1] = at(a)
    const [x2, y2] = at(b)
    if (wallsPainted)
      paths.push({
        d: `M ${x1} ${y1} L ${x2} ${y2}`,
        fill: 'transparent',
        stroke: color,
        strokeWidthPx: 1,
      })
    else node.gridLines.push({ x1, y1, x2, y2, color })
  }
  if (gridColor)
    for (const t of ticks) {
      const v = vPos(t)
      if (horizontal) {
        wall([v, 0, stage.d], [v, stage.h, stage.d], gridColor)
        wall([v, footY, 0], [v, footY, stage.d], gridColor)
      } else {
        wall([0, v, stage.d], [stage.w, v, stage.d], gridColor)
        wall([sideX, v, 0], [sideX, v, stage.d], gridColor)
      }
    }
  // ── Axes: the category axis along the front of the floor, the series axis back along its
  //    side, the value axis up (or along) the front edge; tick marks stand out from them ──
  const tickLen = majorTickLen(vp.scale)
  const axisW = Math.max(1, ptToPx(1, vp.scale))
  const axisSeg = (a: [number, number], b: [number, number], color: string) =>
    node.axisLines.push({ x1: a[0], y1: a[1], x2: b[0], y2: b[1], color, widthPx: axisW })
  // away from the stage: down for an axis that lies, left for one that stands
  const tickOut = (p: Vec3, lying: boolean, color: string) => {
    const [x, y] = at(p)
    axisSeg([x, y], lying ? [x, y + tickLen] : [x - tickLen, y], color)
  }
  if (axisLineDrawn(model.catAxis)) {
    const color = model.catAxis?.lineColor ?? model.valAxis?.lineColor ?? '#888888'
    axisSeg(at(pt(0, 0, 0)), at(pt(catLen, 0, 0)), color)
    if (serAxLabels) axisSeg(at([stage.w, 0, 0]), at([stage.w, 0, stage.d]), color)
    if (model.catAxis?.majorTickOut) {
      const markSkip = Math.max(model.catAxis.tickMarkSkip ?? 1, 1)
      for (let k = 0; k <= slots; k += markSkip) tickOut(pt(k * slot, 0, 0), !horizontal, color)
    }
  }
  if (axisLineDrawn(model.valAxis)) {
    const color = model.valAxis?.lineColor ?? model.catAxis?.lineColor ?? '#888888'
    axisSeg(at(pt(0, 0, 0)), at(pt(0, valLen, 0)), color)
    if (model.valAxis?.majorTickOut)
      for (const t of ticks) tickOut(pt(0, vPos(t), 0), horizontal, color)
  }

  // ── Tick labels along the front edges ──
  if (!valLabelsOff)
    ticks.forEach((t, i) => {
      const text = tickLabels[i]!
      const w = measure(text, labelSizePx)
      const [sx, sy] = at(pt(0, vPos(t), 0))
      node.labels.push({
        text,
        x: horizontal ? sx - w / 2 : sx - valGap * 0.75 - w,
        y: horizontal ? sy + labelSizePx * (barRoom ? 0.68 : 0.4) : sy - labelSizePx * 0.55,
        fontSizePx: labelSizePx,
        color: labelColor,
      })
    })
  const dtTop = Math.max(at([0, -t, 0])[1], at([stage.w, -t, 0])[1])
  // Labels that would still run into one another are thinned, as PowerPoint does once
  // wrapping and turning are not enough: every n-th is drawn
  const catPitch = (() => {
    if (nCats < 2) return Infinity
    const a = at(pt(catPos(0), 0, 0))
    const b = at(pt(catPos(1), 0, 0))
    return horizontal ? Math.abs(b[1] - a[1]) : Math.abs(b[0] - a[0])
  })()
  const pitchNeeded = horizontal
    ? catLabelSizePx * 1.15
    : catRotate
      ? catLabelSizePx / Math.max(rotSin, 0.2)
      : 0
  const drawSkip =
    model.catAxis?.tickLblSkip != null
      ? lblSkip
      : horizontal && catRotDeg == null
        ? crowdedLabelSkip(catPitch * nCats * STAGE_AXIS_FILL, nCats, catLabelSizePx)
        : (crowdMode?.skip ??
          (pitchNeeded > catPitch ? Math.ceil(pitchNeeded / Math.max(catPitch, 0.5)) : 1))
  // beside horizontal bars a name wider than its gutter wraps into the lines its slot holds
  const sideLines = (cat: string): string[] => {
    if (measureCat(cat) <= catW * 1.02) return [cat]
    const room = Math.floor((catPitch * drawSkip) / (catLabelSizePx * 1.2))
    const max = Math.min(Math.max(room, 1), 3)
    const wrapped = wrapToWidth(cat, catW, measureCat)
    const kept = wrapped.slice(0, max)
    if (wrapped.length > max) kept[max - 1] = wrapped.slice(max - 1).join(' ')
    return kept.map((line) => truncateToWidth(line, catW, measureCat))
  }
  if (!catLabelsOff)
    cats.forEach((cat0, i) => {
      if (!cat0 || i >= nCats || i % drawSkip) return
      const [sx, edgeY] = at(horizontal ? pt(catPos(i), 0, 0) : [catPos(i), -t, 0])
      // over a data table the names are its header row, level whatever the camera
      const sy = dt && !horizontal ? dtTop : edgeY
      const label = { fontSizePx: catLabelSizePx, color: catLabelColor }
      if (horizontal) {
        const lines = sideLines(cat0)
        lines.forEach((line, li) =>
          node.labels.push({
            text: line,
            x: sx - nameGap - measureCat(line),
            y: sy - catLabelSizePx * (0.55 - 1.2 * (li - (lines.length - 1) / 2)),
            ...label,
          }),
        )
        return
      }
      if (catRotate) {
        // turned about its left end: a label slanting up ends just under its tick
        const lines = catTurned?.[i] ?? cutName(cat0)
        const widths = lines.map(measureCat)
        const longest = arrayMax(widths, 0)
        const up = catRotUsed < 0
        const pull = up ? cutNamePull(lines, measureCat) : 0
        lines.forEach((line, li) => {
          const w = (longest + widths[li]!) / 2 - pull
          const across = (li - (lines.length - 1) / 2) * catLabelSizePx * 1.2
          node.labels.push({
            text: line,
            x: (up ? sx - w * rotCos - catLabelSizePx * 0.5 : sx - catLabelSizePx * 0.5) + across,
            y: sy + catLabelSizePx * turnedLabelGapEm(rotCos) + (up ? w * rotSin : 0),
            rotationDeg: catRotUsed,
            ...label,
          })
        })
        return
      }
      ;(catWrap?.[i] ?? [cat0]).forEach((line, li) =>
        node.labels.push({
          text: line,
          x: sx - measureCat(line) / 2,
          y: sy + catLabelSizePx * (0.4 + 1.2 * li),
          ...label,
        }),
      )
    })
  if (dt && model.series.length) {
    const [fx0] = at([0, -t, 0])
    const [fx1] = at([stage.w, -t, 0])
    const top = dtTop + (horizontal ? (valLabelsOff ? 0 : labelSizePx * 1.6) : 0)
    // the columns stand under the categories as the camera shows them along the front edge;
    // under horizontal bars they share the stage's width
    const first = horizontal ? Math.min(fx0, fx1) : at([catPos(0), -t, 0])[0]
    const last = horizontal ? Math.max(fx0, fx1) : at([catPos(nCats - 1), -t, 0])[0]
    const colW = horizontal
      ? (last - first) / nCats
      : nCats > 1
        ? Math.abs(last - first) / (nCats - 1)
        : Math.abs(fx1 - fx0)
    const plotX = horizontal ? first : Math.min(first, last) - colW / 2
    addDataTable(node, model, dt, {
      headerTop: top,
      rowsTop: top + (horizontal ? dtHeaderH : catBandH),
      rowH: dtRowH,
      sizePx: dtSizePx,
      left: plotX - Math.min(dtKeyW, Math.max(plotX - pad, 0)),
      plotX,
      plotW: colW * nCats,
      nCols: nCats,
      colOf: (i) => (!horizontal && last < first ? nCats - 1 - i : i),
      ...(horizontal || nCats < 2
        ? {}
        : {
            centres: Array.from({ length: nCats }, (_, i) => at([catPos(i), -t, 0])[0]).sort(
              (a, b) => a - b,
            ),
          }),
      textColor: dt.textColor ?? catLabelColor,
      measure,
      seriesColor,
      lineWidthPx: Math.max(1.5, ptToPx(2.25, vp.scale)),
      ...(horizontal ? { header: cats } : {}),
    })
  }
  // ── Axis titles: beside the stage reading upwards, and centred under it ──
  if (sideAxis?.title)
    node.labels.push({
      text: sideAxis.title,
      x: pad,
      y: room.y + room.h / 2 + sideTitle.w / 2,
      fontSizePx: sideTitle.sizePx,
      color: sideAxis.titleColor ?? sideAxis.labelColor ?? labelColor,
      ...(sideAxis.titleBold ? { bold: true } : {}),
      ...(sideAxis.titleItalic ? { italic: true } : {}),
      rotationDeg: -90,
    })
  if (underAxis?.title)
    node.labels.push({
      text: underAxis.title,
      x: room.x + (room.w - underTitle.w) / 2,
      y: box.h - pad - (legendPos === 'b' ? legendH : 0) - underTitle.sizePx * 1.2,
      fontSizePx: underTitle.sizePx,
      color: underAxis.titleColor ?? underAxis.labelColor ?? labelColor,
      ...(underAxis.titleBold ? { bold: true } : {}),
      ...(underAxis.titleItalic ? { italic: true } : {}),
    })
  const rowSlotOf = (g: StageGroup) => stage.d / g.frameRows
  let serNamesRight = Math.max(at([stage.w, 0, 0])[0], at([stage.w, 0, stage.d])[0]) + 6
  if (serAxLabels)
    model.series.forEach((ser, si) => {
      const g = groupOf(si)
      if (!ser.name || g.grouping !== 'standard' || !g.onSerAx) return
      const [sx, sy] = at([stage.w, 0, (g.rowStart + g.series.indexOf(si) + 0.5) * rowSlotOf(g)])
      serNamesRight = Math.max(serNamesRight, sx + 6 + measure(ser.name, catLabelSizePx))
      node.labels.push({
        text: ser.name,
        x: sx + 6,
        y: sy - catLabelSizePx * 0.35,
        fontSizePx: catLabelSizePx,
        color: catLabelColor,
      })
    })
  if (serAxis?.title)
    node.labels.push({
      text: serAxis.title,
      x: Math.min(serNamesRight + serTitle.sizePx * 0.5, box.w - pad - serTitle.w),
      y: at([stage.w, 0, stage.d / 2])[1] - serTitle.sizePx * 0.55,
      fontSizePx: serTitle.sizePx,
      color: serAxis.titleColor ?? serAxis.labelColor ?? labelColor,
      ...(serAxis.titleBold ? { bold: true } : {}),
      ...(serAxis.titleItalic ? { italic: true } : {}),
    })

  const dlSize = model.dataLabelPt ? ptToPx(model.dataLabelPt, vp.scale) : labelSizePx
  type LabelPlace = 'above' | 'below' | 'right' | 'left' | 'centre'
  /** A point's label: where the file says (c:dLblPos), else where the mark has it by default */
  const dataLabel = (
    si: number,
    i: number,
    anchor: Vec3,
    place: (pos: 'inEnd' | 'ctr' | 'r' | undefined) => LabelPlace,
    middle: Vec3 = anchor,
  ) => {
    const ser = model.series[si]!
    const raw = ser.values[i]
    const ov = pointLabelOverride(model, si, i)
    if (raw == null || !(ov ? !ov.hidden : (ser.dataLabels ?? model.dataLabels))) return
    const text = composeDataLabel(model, si, i, fmtDataLabel(raw, labelFmt(model, si)))
    if (!text) return
    const w = metrics.measure(text, {
      fontFamily: chartFont(model),
      fontSizePx: dlSize,
      bold: !!model.dataLabelBold,
      italic: false,
    })
    const pos = (ov && 'pos' in ov ? ov.pos : undefined) ?? model.dataLabelPos
    const where = place(pos)
    const [sx, sy] = at(where === 'centre' ? middle : anchor)
    const gap = dlSize * 0.3
    node.labels.push({
      text,
      x: where === 'right' ? sx + gap : where === 'left' ? sx - gap - w : sx - w / 2,
      y:
        where === 'above'
          ? sy - dlSize * 1.25
          : where === 'below'
            ? sy + dlSize * 0.2
            : sy - dlSize * 0.55,
      fontSizePx: dlSize,
      color: ov?.color ?? labelColor,
      ...(model.dataLabelBold ? { bold: true } : {}),
      ...labelBoxOf(model, si, i, w),
    })
  }
  // a point of a line or an area: above it, right of it, or on it
  const pointPlace = (pos: 'inEnd' | 'ctr' | 'r' | undefined): LabelPlace =>
    pos === 'r' ? 'right' : pos === 'ctr' ? 'centre' : 'above'

  const base = Math.min(Math.max(0, min), max)
  const drawRibbons = (g: StageGroup, only?: number) => {
    // ── Ribbons: a flat strip per series, as deep as its row less the gap ──
    const rowSlot = rowSlotOf(g)
    const ribbonD = rowSlot / (1 + g.gapDepth)
    const strips: Array<{ centre: Vec3; pts: Vec3[]; color: string }> = []
    const ribbonPicks: Array<() => void> = []
    g.series.forEach((si, k) => {
      if (only != null && k !== only) return
      const z0 = (g.rowStart + k) * rowSlot + (rowSlot - ribbonD) / 2
      const z1 = z0 + ribbonD
      const color = seriesColor(si)
      const picks: PickPoint[] = []
      for (let i = 0; i < nCats; i++) {
        const v = valueAt(si, i)
        if (v == null) continue
        const here = Math.min(Math.max(v, min), max)
        const [px, py] = at([catPos(i), vPos(here), (z0 + z1) / 2])
        picks.push({ x: px, y: py, pt: i })
        dataLabel(si, i, [catPos(i), vPos(here), z0], pointPlace)
        const next = valueAt(si, i + 1)
        if (next == null || i + 1 >= nCats) continue
        const there = Math.min(Math.max(next, min), max)
        const a: Vec3 = [catPos(i), vPos(here), z0]
        const b: Vec3 = [catPos(i + 1), vPos(there), z0]
        strips.push({
          centre: [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2, (z0 + z1) / 2],
          pts: [a, b, [b[0], b[1], z1], [a[0], a[1], z1]],
          color,
        })
      }
      const [fx, fy] = at([0, 0, z0])
      const [bx, by] = at([0, 0, z1])
      ribbonPicks.unshift(() =>
        pickLine(node, si, picks, {
          line: true,
          widthPx: Math.max(Math.hypot(bx - fx, by - fy), 4),
          markerR: 0,
        }),
      )
    })
    // the ribbon in front is picked first where two cross
    for (const pick of ribbonPicks) pick()
    for (const strip of paintOrder(strips, cam, 0, 1)) {
      const [a, b, c] = strip.pts as [Vec3, Vec3, Vec3]
      // the strip's normal, turned to the side the eye is on
      const u: Vec3 = [b[0] - a[0], b[1] - a[1], b[2] - a[2]]
      const w: Vec3 = [c[0] - b[0], c[1] - b[1], c[2] - b[2]]
      let n: Vec3 = [
        u[1] * w[2] - u[2] * w[1],
        u[2] * w[0] - u[0] * w[2],
        u[0] * w[1] - u[1] * w[0],
      ]
      const len = Math.hypot(...n) || 1
      n = [n[0] / len, n[1] / len, n[2] / len]
      const sight = cam.viewAt(strip.centre)
      if (n[0] * sight[0] + n[1] * sight[1] + n[2] * sight[2] > 0) n = [-n[0], -n[1], -n[2]]
      const fill = shade(strip.color, shadeOfNormal(n))
      paths.push({ d: polyPath(strip.pts.map(at)), fill, stroke: fill, strokeWidthPx: 0.5 })
    }
  }
  const drawSlabs = (g: StageGroup, only?: number) => {
    const stacked = g.stacked
    const rowSlot = rowSlotOf(g)
    // ── Areas: a slab per series, as deep as its row less the gap; stacked, the slabs of
    //    one row lie on one another. Each is painted far faces first, its front last ──
    const slabD = rowSlot / (1 + g.gapDepth)
    const run = new Array<number>(nCats).fill(0)
    const slabs: Array<{ centre: Vec3; si: number; z0: number; from: number[]; to: number[] }> = []
    g.series.forEach((si, k) => {
      if (only != null && k !== only) return
      if (!model.series[si]!.values.some((v) => v != null)) return
      const row = g.rowStart + (stacked ? 0 : k)
      const z0 = row * rowSlot + (rowSlot - slabD) / 2
      const from = run.map((v) => (stacked ? v : base))
      const to = from.map((v, i) => {
        const value = valueAt(si, i) ?? 0
        return stacked ? v + Math.max(value, 0) : value
      })
      if (stacked) to.forEach((v, i) => (run[i] = v))
      slabs.push({ centre: [stage.w / 2, 0, z0 + slabD / 2], si, z0, from, to })
    })
    const clamp = (v: number) => vPos(Math.min(Math.max(v, min), max))
    // rows from the back; in one row the bands from the bottom
    const ordered = stacked ? slabs : paintOrder(slabs, cam, 0, 1)
    for (const slab of ordered) {
      const color = seriesColor(slab.si)
      const z1 = slab.z0 + slabD
      const xs = slab.to.map((_, i) => catPos(i))
      const top = slab.to.map(clamp)
      const foot = slab.from.map(clamp)
      const grad = seriesGrads[slab.si] ?? null
      const face = (pts: Vec3[], normal: Vec3, far = 0, pieces?: Vec3[][]) => {
        const mid = pts.reduce<Vec3>(
          (a, q) => [a[0] + q[0] / pts.length, a[1] + q[1] / pts.length, a[2] + q[2] / pts.length],
          [0, 0, 0],
        )
        const sight = cam.viewAt(mid)
        if (normal[0] * sight[0] + normal[1] * sight[1] + normal[2] * sight[2] >= 0) return null
        const tone = shadeOfNormal(normal)
        return {
          far,
          paint: () => {
            if (grad && pieces)
              for (const piece of pieces) paintFace(piece, tone, color, grad, true, undefined, pts)
            else paintFace(pts, tone, color, grad, true)
          },
        }
      }
      const outline = (z: number): Vec3[] => [
        ...xs.map((x, i): Vec3 => [x, top[i]!, z]),
        ...xs.map((x, i): Vec3 => [x, foot[i]!, z]).reverse(),
      ]
      const columns = (z: number): Vec3[][] =>
        xs.slice(0, -1).map((x, i) => [
          [x, top[i]!, z],
          [xs[i + 1]!, top[i + 1]!, z],
          [xs[i + 1]!, foot[i + 1]!, z],
          [x, foot[i]!, z],
        ])
      const end = (i: number, side: 1 | -1) =>
        face(
          [
            [xs[i]!, top[i]!, slab.z0],
            [xs[i]!, top[i]!, z1],
            [xs[i]!, foot[i]!, z1],
            [xs[i]!, foot[i]!, slab.z0],
          ],
          [side, 0, 0],
        )
      const last = nCats - 1
      const leftEnd = xs[0]! <= xs[last]! ? 0 : last
      const roofs = xs.slice(0, -1).map((x, i) => {
        // a band with another lying on it shows no roof there
        if (stacked && (slab.to[i]! < run[i]! || slab.to[i + 1]! < run[i + 1]!)) return null
        const dx = xs[i + 1]! - x
        const dy = top[i + 1]! - top[i]!
        const len = Math.hypot(dx, dy) || 1
        // the roof looks up, away from the slab under it
        const up = dx >= 0 ? 1 : -1
        return face(
          [
            [x, top[i]!, slab.z0],
            [xs[i + 1]!, top[i + 1]!, slab.z0],
            [xs[i + 1]!, top[i + 1]!, z1],
            [x, top[i]!, z1],
          ],
          [(-dy / len) * up, (dx / len) * up, 0],
          cam.farKey(0, (x + xs[i + 1]!) / 2),
        )
      })
      const faces = [
        face(outline(z1), [0, 0, 1], 0, columns(z1)),
        end(leftEnd, -1),
        end(last - leftEnd, 1),
        ...roofs.filter((f) => f != null).sort((a, b) => b.far - a.far),
        face(outline(slab.z0), [0, 0, -1], 0, columns(slab.z0)),
      ]
      for (const f of faces) f?.paint()
      const front = xs.map((x, i) => {
        const [px, py] = at([x, top[i]!, slab.z0])
        return { x: px, y: py, pt: i }
      })
      pickArea(
        node,
        slab.si,
        front,
        xs.map((x, i) => at([x, foot[i]!, slab.z0])[1]),
      )
      xs.forEach((x, i) => dataLabel(slab.si, i, [x, top[i]!, slab.z0], pointPlace))
    }
  }
  interface BarSolid {
    centre: Vec3
    spec: SolidSpec
    color: string
    grad: StageGradient | null
    si: number
    i: number
    stacked: boolean
  }
  // ── Bars: clustered side by side, stacked end on end, standard one row per series ──
  const barSolids = (g: StageGroup, only: number | undefined, sharedRow: number): BarSolid[] => {
    const { grouping, stacked } = g
    const posSums = posSumsOf.get(g)!
    const negSums = negSumsOf.get(g)!
    const rowSlot = rowSlotOf(g)
    const barW = slot / ((grouping === 'clustered' ? g.series.length : 1) + gapW)
    const barD = rowSlot / (1 + g.gapDepth)
    const solids: BarSolid[] = []
    const run = { pos: new Array<number>(nCats).fill(0), neg: new Array<number>(nCats).fill(0) }
    g.series.forEach((si, k) => {
      if (only != null && k !== only) return
      const ser = model.series[si]!
      const shape: BarShape3D = ser.shape ?? model.barShape ?? 'box'
      const toMax = shape === 'coneToMax' || shape === 'pyramidToMax'
      for (let i = 0; i < nCats; i++) {
        const v = valueAt(si, i)
        if (v == null) continue
        const up = v >= 0
        let from = base
        let to = Math.min(Math.max(v, min), max)
        let tip = to
        if (stacked) {
          const acc = up ? run.pos : run.neg
          from = Math.min(Math.max(acc[i]!, min), max)
          acc[i] = acc[i]! + v
          to = Math.min(Math.max(acc[i]!, min), max)
          tip = up ? posSums[i]! : negSums[i]!
        }
        if (toMax) tip = up ? max : min
        if (Math.abs(vPos(to) - vPos(from)) < 0.5 || ser.noFill) continue
        const across =
          grouping === 'clustered'
            ? catPos(i) - (barW * g.series.length) / 2 + (k + 0.5) * barW
            : catPos(i)
        const depth = (g.rowStart + (grouping === 'standard' ? k : 0) + 0.5) * rowSlot
        const spec: SolidSpec = {
          shape,
          valueAxis: horizontal ? 0 : 1,
          across,
          depth,
          halfAcross: barW / 2,
          halfDepth: barD / 2,
          from: vPos(from),
          to: vPos(to),
          scaleFrom: taperAt(shape, from, base, tip),
          scaleTo: taperAt(shape, to, base, tip),
        }
        solids.push({
          // two types standing in one another: whichever starts nearer the floor is painted
          // first, the later type over the earlier
          centre: sharedRow
            ? pt(across, spec.from + sharedRow, depth)
            : pt(across, (spec.from + spec.to) / 2, depth),
          spec,
          color: ser.pointColors?.[i] ?? seriesColor(si),
          grad: ser.pointColors?.[i]
            ? null
            : (gradOf(ser.pointFills?.[i]) ?? seriesGrads[si] ?? null),
          si,
          i,
          stacked,
        })
      }
    })
    return solids
  }
  const drawBars = (solids: BarSolid[], shared: boolean) => {
    const axis = horizontal ? 0 : 1
    // an end that lies inside a bar of another type in the same place shows no cap
    const buried = ({ spec }: BarSolid) =>
      shared &&
      solids.some(
        (o) =>
          Math.abs(o.spec.across - spec.across) < 1e-6 &&
          Math.min(o.spec.from, o.spec.to) < spec.to - 1e-6 &&
          spec.to < Math.max(o.spec.from, o.spec.to) - 1e-6,
      )
    for (const solid of paintOrder(solids, cam, horizontal ? 1 : 0, horizontal ? 0 : 1)) {
      const outline: Array<[number, number]> = []
      const all = solidFaces(solid.spec, cam)
      const faces = buried(solid)
        ? all.filter((f) => !f.pts.every((q) => Math.abs(q[axis] - solid.spec.to) < 1e-6))
        : all
      // the facets of a round side share one run of the gradient
      const side = solid.grad ? faces.filter((f) => f.round).flatMap((f) => f.pts) : []
      for (const face of faces) {
        outline.push(...face.pts.map(at))
        paintFace(
          face.pts,
          face.shade,
          solid.color,
          solid.grad,
          !!face.round,
          face.round && side.length ? side : undefined,
        )
      }
      if (outline.length >= 3)
        (node.picks ??= []).push({ row: solid.si, pt: solid.i, poly: hullOf(outline) })
      const { spec, stacked } = solid
      const front = spec.depth - spec.halfDepth
      const rising = spec.to >= spec.from
      // beyond the end of a clustered bar, the middle of a stacked segment, unless the file
      // says inside the end or the middle
      dataLabel(
        solid.si,
        solid.i,
        pt(spec.across, spec.to, front),
        (pos) =>
          pos === 'ctr' || (stacked && pos !== 'inEnd')
            ? 'centre'
            : horizontal
              ? rising === (pos !== 'inEnd')
                ? 'right'
                : 'left'
              : rising === (pos !== 'inEnd')
                ? 'above'
                : 'below',
        pt(spec.across, (spec.from + spec.to) / 2, front),
      )
    }
  }
  // one type alone is one call; of several, the far rows first, and bars of two types that
  // stand in the same row together
  const parts =
    groups.length === 1
      ? [{ g: main, only: undefined, z: 0 }]
      : groups
          .flatMap((g) =>
            g.grouping === 'standard'
              ? g.series.map((_, k) => ({ g, only: k as number | undefined, z: g.rowStart + k }))
              : [{ g, only: undefined, z: g.rowStart }],
          )
          .map((part) => ({ ...part, z: (part.z + 0.5) * rowSlotOf(part.g) }))
          .sort((a, b) => cam.farKey(2, b.z) - cam.farKey(2, a.z))
  for (let k = 0; k < parts.length; k++) {
    const { g, only, z } = parts[k]!
    if (g.kind === 'line') drawRibbons(g, only)
    else if (g.kind === 'area') drawSlabs(g, only)
    else {
      const sameRow = (q: (typeof parts)[number] | undefined) =>
        q?.g.kind === 'bar' && Math.abs(q.z - z) < 1e-6
      const solids: BarSolid[] = []
      const shared = sameRow(parts[k + 1])
      for (let n = 1; sameRow(parts[k]); k++, n++)
        solids.push(...barSolids(parts[k]!.g, parts[k]!.only, shared ? n * 0.01 : 0))
      k--
      drawBars(solids, shared)
    }
  }

  addLegend()
  return node
}

/** Category texts as PowerPoint shows them: a chart without a category cache labels its
 *  slots 1..N (the model keeps the names empty; the placeholder is display-only). */
function displayCategories(model: ChartModel): string[] {
  const cats = model.categories
  return cats.length && cats.every((c) => c === '') ? cats.map((_, i) => String(i + 1)) : cats
}

interface DataTableLayout {
  /** top of the table outline (the category header band starts here) */
  headerTop: number
  /** top of the first series row */
  rowsTop: number
  rowH: number
  sizePx: number
  left: number
  plotX: number
  plotW: number
  nCols: number
  /** column slot of category i (a reversed category axis mirrors the slots) */
  colOf: (i: number) => number
  textColor: string
  measure: (text: string, sizePx: number) => number
  seriesColor: (i: number) => string
  lineWidthPx: number
  /** header texts to draw (the vertical builder's header is the axis label band it already drew) */
  header?: string[]
  /** Where each column slot is centred when the slots are not all one width: under a stage
   *  seen in perspective */
  centres?: number[]
}

/** Data table (c:dTable): a legend-key column left of the plot, one row per series, one
 *  cell per category slot; borders/outline per the table flags. */
function addDataTable(
  node: ChartRenderNode,
  model: ChartModel,
  dt: NonNullable<ChartModel['dataTable']>,
  L: DataTableLayout,
): void {
  const { rowH, sizePx, left, plotX, plotW, nCols, colOf, textColor, measure, seriesColor } = L
  const serKind = (ser: (typeof model.series)[number]) => ser.plotKind ?? model.kind
  const lineColor = dt.lineColor ?? gridDefaults(model).major
  const slotW = plotW / nCols
  const right = plotX + plotW
  const bottom = L.rowsTop + model.series.length * rowH
  const line = (x1: number, y1: number, x2: number, y2: number) =>
    node.gridLines.push({ x1, y1, x2, y2, color: lineColor, widthPx: 1 })
  if (dt.outline) {
    line(left, L.headerTop, right, L.headerTop)
    line(left, bottom, right, bottom)
    line(left, L.headerTop, left, bottom)
    line(right, L.headerTop, right, bottom)
  }
  if (dt.horzBorder)
    for (let r = 0; r < model.series.length; r++)
      line(left, L.rowsTop + r * rowH, right, L.rowsTop + r * rowH)
  const centreOf = (slot: number) => L.centres?.[slot] ?? plotX + (slot + 0.5) * slotW
  if (dt.vertBorder) {
    line(plotX, L.headerTop, plotX, bottom)
    for (let i = 1; i < nCols; i++) {
      const x = L.centres ? (centreOf(i - 1) + centreOf(i)) / 2 : plotX + i * slotW
      line(x, L.headerTop, x, bottom)
    }
  }
  const fitCell = (text: string, cx: number, y: number) => {
    const w = measure(text, sizePx)
    // overlong cells shrink to the slot instead of colliding with their neighbors
    const size = w > slotW * 0.95 ? Math.max(sizePx * ((slotW * 0.95) / w), 4) : sizePx
    node.labels.push({
      text,
      x: cx - (w * size) / sizePx / 2,
      y: y + (sizePx - size) * 0.6,
      fontSizePx: size,
      color: textColor,
    })
  }
  L.header?.forEach((text, i) => {
    if (i >= nCols) return
    const hdrH = L.rowsTop - L.headerTop
    fitCell(text, centreOf(colOf(i)), L.headerTop + (hdrH - sizePx * 1.2) / 2)
  })
  model.series.forEach((ser, si) => {
    const rowY = L.rowsTop + si * rowH
    const textY = rowY + (rowH - sizePx * 1.2) / 2
    let kx = left + sizePx * 0.3
    if (dt.showKeys) {
      // keys share one ~1.7em column; a line series shows its line sample (+ marker)
      // instead of a swatch, like the legend (PowerPoint measured)
      const keyW = sizePx * DT_KEY_EM
      if (serKind(ser) === 'line') {
        const cy = rowY + rowH / 2
        node.polylines.push({
          points: [kx, cy, kx + keyW, cy],
          color: seriesColor(si),
          widthPx: L.lineWidthPx,
        })
        if (ser.marker)
          node.markers.push({ x: kx + keyW / 2, y: cy, r: sizePx * 0.28, color: seriesColor(si) })
      } else {
        node.swatches.push({
          x: kx,
          y: rowY + rowH / 2 - sizePx * 0.25,
          w: keyW,
          h: sizePx * 0.5,
          color: seriesColor(si),
        })
      }
      kx += sizePx * (DT_KEY_EM + 0.1)
    }
    // unnamed series take PowerPoint's "Series N" placeholder (N = c:idx + 1)
    const name = ser.name ?? `Series${(ser.paletteIdx ?? si) + 1}`
    node.labels.push({ text: name, x: kx, y: textY, fontSizePx: sizePx, color: textColor })
    const fmt = ser.valFmt ?? (ser.secondaryAxis ? model.valAxis2?.numFmt : model.valAxis?.numFmt)
    ser.values.forEach((v, i) => {
      if (v == null || i >= nCols) return
      fitCell(fmtDataLabel(v, fmt), centreOf(colOf(i)), textY)
    })
  })
}

/** Width of the data table's legend-key column: key swatch + widest series name + padding */
function dataTableKeyW(
  model: ChartModel,
  dt: NonNullable<ChartModel['dataTable']>,
  sizePx: number,
  measure: (text: string, sizePx: number) => number,
): number {
  return (
    (dt.showKeys ? sizePx * (DT_KEY_EM + 0.1) : 0) +
    arrayMax(
      model.series.map((sr, si) =>
        measure(sr.name ?? `Series${(sr.paletteIdx ?? si) + 1}`, sizePx),
      ),
      0,
    ) +
    sizePx * 1.2
  )
}

// ── Horizontal bars (barDir='bar': categories on the y axis, values on the x axis) ──

function buildHBarNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  media?: MediaResolver,
): ChartRenderNode | null {
  const pointFill = pointFillResolver(vp, media)
  const grouping = model.grouping ?? 'clustered'
  const stacked = grouping === 'stacked' || grouping === 'percentStacked'
  const node = emptyChartNode(id, sourceId, box)
  const hCats = displayCategories(model)

  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const valLabelsOff =
    !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden || !!model.valAxis?.tickLblGarbage
  const valNoReserve = !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden
  const catLabelSizePx = ptToPx(
    model.catAxis?.labelSizePt ?? model.valAxis?.labelSizePt ?? chartTextPt(model),
    vp.scale,
  )
  const catLabelColor = model.catAxis?.labelColor ?? labelColor
  const style = (sizePx: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  })
  const measure = (text: string, sizePx: number) => metrics.measure(text, style(sizePx))
  const palette = chartPalette(model)
  const seriesColor = (i: number) =>
    model.series[i]?.color ?? palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!

  const allVals = model.series.flatMap((s) => s.values.filter((v): v is number => v != null))
  if (!allVals.length) return null
  const catCount = arrayMax(
    model.series.map((s) => s.values.length),
    Math.max(model.categories.length, 1),
  )
  const catAbsTotals = Array.from({ length: catCount }, (_, i) =>
    model.series.reduce((a, s) => a + Math.abs(s.values[i] ?? 0), 0),
  )
  const valueAt = (si: number, i: number): number | null => {
    const v = model.series[si]?.values[i]
    if (v == null) return null
    if (grouping !== 'percentStacked') return v
    return (v / (catAbsTotals[i] || 1)) * 100
  }
  let dataMax: number
  let dataMin: number
  if (stacked) {
    const posSums = Array.from({ length: catCount }, (_, i) =>
      model.series.reduce((a, _s, si) => a + Math.max(valueAt(si, i) ?? 0, 0), 0),
    )
    const negSums = Array.from({ length: catCount }, (_, i) =>
      model.series.reduce((a, _s, si) => a + Math.min(valueAt(si, i) ?? 0, 0), 0),
    )
    dataMax = arrayMax(posSums, 0)
    dataMin = arrayMin(negSums, 0)
  } else {
    dataMax = arrayMax(allVals, 0)
    dataMin = arrayMin(allVals, 0)
  }
  // Percent stacked: the value axis is exactly 0-100% (−100% with negative stacks)
  if (grouping === 'percentStacked') {
    dataMax = 100
    dataMin = dataMin < 0 ? -100 : 0
  }
  // Horizontal value ticks also space by physical length: label width bounds the
  // interval count (python-pptx 6-up barH sheets measured: ~330px plots show 2
  // intervals - range 5.25 -> unit 5, 12.9 -> 10, 100% -> 50%)
  const maxIntervalsH = Math.max(2, Math.min(8, Math.floor(box.w / (labelSizePx * 4.5))))
  const { min, max, ticks } = ppTicks(
    model.valAxis?.min ?? dataMin,
    model.valAxis?.max ?? dataMax,
    model.valAxis?.min == null && grouping !== 'percentStacked',
    model.valAxis?.max == null && grouping !== 'percentStacked',
    true,
    maxIntervalsH,
    false,
    model.valAxis?.majorUnit,
  )

  // Layout: left category-label width + bottom value-tick row + legend
  const pad = Math.max(4, box.w * 0.01)
  const legendPos = model.legendPos
  const legendH =
    legendPos === 't' || legendPos === 'b'
      ? seriesLegendBand(model, labelSizePx, measure, box.w, legendPadPx(vp)).h
      : 0
  const catLabelsOff =
    !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden || !!model.catAxis?.tickLblGarbage
  // garbage labels hide the text but keep their reserved width (same split as the vertical builder)
  const catNoReserve = !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden
  // Axis titles: the category title stands on the left (rotated), the value title lies under the tick row
  const axisTitleStyle = (a: ChartModel['valAxis'], dflt: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: a?.titleSizePt ? ptToPx(a.titleSizePt, vp.scale) : dflt,
    bold: !!a?.titleBold,
    italic: !!a?.titleItalic,
  })
  const catTitleStyle = axisTitleStyle(model.catAxis, catLabelSizePx)
  const valTitleStyle = axisTitleStyle(model.valAxis, labelSizePx)
  const catTitleW =
    model.catAxis?.title && !model.catAxis.titleOverlay ? catTitleStyle.fontSizePx * 1.2 + 8 : 0
  const valTitleH =
    model.valAxis?.title && !model.valAxis.titleOverlay
      ? valTitleStyle.fontSizePx * 1.2 + labelSizePx * 0.4
      : 0
  // Data table under the plot: a category header row plus one row per series, its key
  // column sharing the category-label gutter (PowerPoint widens the gutter to fit the names)
  const dt = model.dataTable
  const dtSizePx = dt ? ptToPx(dt.sizePt ?? chartTextPt(model), vp.scale) : 0
  const dtRowH = dtSizePx * DT_HBAR_ROW_EM
  const dtHeaderH = dt ? dtSizePx * DT_HBAR_HEADER_EM : 0
  const dtRows = dt ? model.series.length : 0
  const dtKeyW = dt ? dataTableKeyW(model, dt, dtSizePx, measure) : 0
  // (PowerPoint: 11pt under the frame top at 18pt text, 9pt under the title at 10pt)
  const plotY =
    (legendPos === 't' ? pad + legendH + 4 : 0) + labelSizePx * 0.25 + ptToPx(6.5, vp.scale)
  // Side legends reserve their true column width (mirrors the vertical builder); addSeriesLegend
  // draws at plot.x + plot.w + 8 with 0.5em swatch + 4px gap entries
  const legendW =
    (legendPos === 'r' || legendPos === 'l' || legendPos === 'tr') &&
    !model.legendOverlay &&
    model.series.some((s) => s.name)
      ? labelSizePx * 0.5 +
        4 +
        arrayMax(
          model.series.map((s) => measure(s.name ?? '', labelSizePx)),
          0,
        ) +
        8
      : 0
  const plotR = box.w - pad - labelSizePx * 0.7 - legendW
  // Bottom row = 0.75em tick gap + one label line (PPT-measured ≈2em at 18pt)
  const valRowH = labelSizePx * (valNoReserve ? (dt ? 0 : 0.5) : 2.0)
  const plotB =
    box.h -
    pad -
    valTitleH -
    valRowH -
    dtHeaderH -
    dtRows * dtRowH -
    (legendPos === 'b' ? legendH : 0)
  // An explicit inner plot rect wins over the heuristics — decks position hbar
  // frames partly off-slide and rely on the manual layout for what stays visible
  const L = model.plotLayout
  const n = Math.max(model.categories.length, 1)
  const plotH = L ? Math.max(L.h * box.h, 10) : Math.max(plotB - plotY, 0)
  const catSkip =
    model.catAxis?.tickLblSkip ??
    (model.catAxis?.labelRotDeg == null ? crowdedLabelSkip(plotH, n, catLabelSizePx) : 1)
  // the gutter is as wide as the names drawn in it, up to 35% of the frame: a longer name
  // is cut (PowerPoint measured)
  const catLabelMaxW = L ? Infinity : box.w * HBAR_LABEL_MAX_FRAC
  const catTexts = hCats.map((c) =>
    truncateToWidth(c, catLabelMaxW, (t) => measure(t, catLabelSizePx)),
  )
  const catLabelW = catNoReserve
    ? 0
    : arrayMax(
        catTexts.filter((_, i) => i % catSkip === 0).map((c) => measure(c, catLabelSizePx)),
        0,
      )
  const catGap = catLabelSizePx * HBAR_LABEL_GAP_EM
  const plotX = pad + catTitleW + Math.max(catLabelW + catGap, dtKeyW)
  const plot = L
    ? {
        x: L.x * box.w,
        y: L.y * box.h,
        w: Math.max(L.w * box.w, 10),
        h: Math.max(L.h * box.h, 10),
      }
    : {
        x: plotX,
        y: plotY,
        w: Math.max(plotR - plotX, 10),
        h: plotH,
      }

  // c:orientation maxMin flips the mapping (max at the left)
  const rev = !!model.valAxis?.reversed
  const xOf = (v: number) => {
    const f = (v - min) / (max - min || 1)
    return plot.x + plot.w * (rev ? 1 - f : f)
  }

  // Value ticks (x axis, bottom) + vertical grid
  const gridColor = majorGridColor(model.valAxis, model)
  const tickLabels = ticks.map((t) => (grouping === 'percentStacked' ? `${fmtNum(t)}%` : fmtNum(t)))
  ticks.forEach((t, i) => {
    const x = xOf(t)
    if (gridColor && t !== min) {
      node.gridLines.push({
        x1: x,
        y1: plot.y,
        x2: x,
        y2: plot.y + plot.h,
        color: gridColor,
        ...(model.valAxis?.gridDash ? { dash: [4, 4] } : {}),
      })
    }
    if (valLabelsOff) return
    const text = tickLabels[i]!
    node.labels.push({
      text,
      x: x - measure(text, labelSizePx) / 2,
      y: plot.y + plot.h + labelSizePx * 0.75,
      fontSizePx: labelSizePx,
      color: labelColor,
    })
  })
  const axisColor = model.valAxis?.lineColor ?? model.catAxis?.lineColor ?? '#888888'
  const axisW = Math.max(1, ptToPx(1, vp.scale))
  const tickLen = majorTickLen(vp.scale)
  if (axisLineDrawn(model.valAxis)) {
    node.axisLines.push({
      x1: plot.x,
      y1: plot.y + plot.h,
      x2: plot.x + plot.w,
      y2: plot.y + plot.h,
      color: axisColor,
      widthPx: axisW,
    })
    if (model.valAxis?.majorTickOut)
      for (const t of ticks) {
        const x = xOf(t)
        const y = plot.y + plot.h
        node.axisLines.push({
          x1: x,
          y1: y,
          x2: x,
          y2: y + tickLen,
          color: axisColor,
          widthPx: axisW,
        })
      }
  }
  if (axisLineDrawn(model.catAxis)) {
    node.axisLines.push({
      x1: plot.x,
      y1: plot.y,
      x2: plot.x,
      y2: plot.y + plot.h,
      color: axisColor,
      widthPx: axisW,
    })
    if (model.catAxis?.majorTickOut) {
      const rows = Math.max(model.categories.length, 1)
      for (let k = 0; k <= rows; k++) {
        const y = plot.y + (k * plot.h) / rows
        node.axisLines.push({
          x1: plot.x,
          y1: y,
          x2: plot.x - tickLen,
          y2: y,
          color: axisColor,
          widthPx: axisW,
        })
      }
    }
  }

  if (model.valAxis?.title) {
    const a = model.valAxis
    const tw = metrics.measure(a.title!, valTitleStyle)
    node.labels.push({
      text: a.title!,
      x: plot.x + (plot.w - tw) / 2,
      y: box.h - pad - (legendPos === 'b' ? legendH : 0) - valTitleStyle.fontSizePx * 1.2,
      fontSizePx: valTitleStyle.fontSizePx,
      color: a.titleColor ?? labelColor,
      ...(a.titleBold ? { bold: true } : {}),
      ...(a.titleItalic ? { italic: true } : {}),
    })
  }
  if (model.catAxis?.title) {
    const a = model.catAxis
    const tw = metrics.measure(a.title!, catTitleStyle)
    node.labels.push({
      text: a.title!,
      x: pad,
      y: plot.y + plot.h / 2 + tw / 2,
      fontSizePx: catTitleStyle.fontSizePx,
      color: a.titleColor ?? catLabelColor,
      ...(a.titleBold ? { bold: true } : {}),
      ...(a.titleItalic ? { italic: true } : {}),
      rotationDeg: -90,
    })
  }

  // Category labels (y axis, left). PowerPoint default (minMax) puts the first category at the
  // BOTTOM for horizontal bars; c:orientation maxMin flips the first one to the top
  const slotH = plot.h / n
  const rowY = (i: number) => {
    const pos = model.catAxis?.reversed ? i : n - 1 - i
    return plot.y + pos * slotH
  }
  if (!catLabelsOff)
    catTexts.forEach((cat, i) => {
      if (i % catSkip) return
      node.labels.push({
        text: cat,
        x: plot.x - catGap - measure(cat, catLabelSizePx),
        y: rowY(i) + slotH / 2 - catLabelSizePx * 0.55,
        fontSizePx: catLabelSizePx,
        color: catLabelColor,
      })
    })

  // Data bars
  const gap = (model.gapWidthPct ?? 150) / 100
  const dlSize = model.dataLabelPt ? ptToPx(model.dataLabelPt, vp.scale) : labelSizePx * 0.9
  const dLbl = (
    si: number,
    catIdx: number,
    x: number,
    yMid: number,
    v: number,
    inside: boolean,
  ) => {
    if (plot.h < 1 || !(model.series[si]?.dataLabels ?? model.dataLabels)) return
    const text = composeDataLabel(model, si, catIdx, fmtDataLabel(v, labelFmt(model, si)))
    if (!text) return
    const ov = pointLabelOverride(model, si, catIdx)
    const size = ov?.sizePt ? ptToPx(ov.sizePt, vp.scale) : dlSize
    node.labels.push({
      text,
      x: inside ? x - measure(text, size) / 2 : x,
      y: yMid - size * 0.55,
      fontSizePx: size,
      color: inside ? '#FFFFFF' : (ov?.color ?? '#404040'),
      ...((ov?.text != null ? ov.bold : model.dataLabelBold) ? { bold: true } : {}),
      ...labelBoxOf(model, si, catIdx, measure(text, size)),
    })
  }
  // A bar's label, where its position puts it: centred on the bar in white, or just inside
  // or beyond the end its value points to
  const barLabel = (
    si: number,
    i: number,
    xL: number,
    xR: number,
    yMid: number,
    tipRight: boolean,
    v: number,
    stackedBar: boolean,
  ) => {
    const pos = barLabelPos(model, stackedBar)
    const text = composeDataLabel(model, si, i, fmtDataLabel(v, labelFmt(model, si)))
    const along = barLabelAlong(pos, xL, xR, !tipRight, measure(text, dlSize), 4)
    dLbl(si, i, along, yMid, v, pos === 'ctr')
  }
  if (stacked) {
    const barH = slotH / (1 + gap)
    for (let i = 0; i < n; i++) {
      const y = rowY(i) + (slotH - barH) / 2
      let posAcc = 0
      let negAcc = 0
      model.series.forEach((ser, si) => {
        const v = valueAt(si, i)
        if (v == null || v === 0) return
        const from = v > 0 ? posAcc : negAcc
        const to = from + v
        if (v > 0) posAcc = to
        else negAcc = to
        if (ser.noFill) return
        // min/max in screen space: a reversed axis flips which value maps further right
        const xL = Math.min(xOf(from), xOf(to))
        const xR = Math.max(xOf(from), xOf(to))
        node.bars.push({
          x: xL,
          y,
          w: Math.max(xR - xL, 0.5),
          h: barH,
          color: ser.pointColors?.[i] ?? seriesColor(si),
          ...pointFill(ser.pointFills?.[i]),
        })
        pickRect(node, si, i, { x: xL, y, w: Math.max(xR - xL, 0.5), h: barH })
        barLabel(si, i, xL, xR, y + barH / 2, v >= 0 !== rev, ser.values[i]!, true)
      })
    }
  } else {
    const sCount = Math.max(model.series.length, 1)
    const ov = Math.max(-1, Math.min(1, (model.overlapPct ?? 0) / 100))
    const barH = slotH / (1 + (1 - ov) * (sCount - 1) + gap)
    const step = barH * (1 - ov)
    const groupH = barH + step * (sCount - 1)
    const base = Math.max(min, 0)
    model.series.forEach((ser, si) => {
      const color = seriesColor(si)
      ser.values.forEach((v, i) => {
        if (v == null || i >= n || ser.noFill) return
        // PowerPoint stacks horizontal-bar series bottom-up: series 1 sits nearest the
        // category axis (the bottom of the group), later series above it; a maxMin
        // category axis flips the group so series 1 is on top
        const slotIdx = model.catAxis?.reversed ? si : sCount - 1 - si
        const y = rowY(i) + (slotH - groupH) / 2 + slotIdx * step
        const xL = Math.min(xOf(v), xOf(base))
        const xR = Math.max(xOf(v), xOf(base))
        node.bars.push({
          x: xL,
          y,
          w: Math.max(xR - xL, 0.5),
          h: barH,
          color: ser.pointColors?.[i] ?? color,
          ...pointFill(ser.pointFills?.[i]),
        })
        pickRect(node, si, i, { x: xL, y, w: Math.max(xR - xL, 0.5), h: barH })
        // outer tip flips with a reversed axis (screen-space edges)
        barLabel(si, i, xL, xR, y + barH / 2, v >= 0 !== rev, v, false)
      })
    })
  }

  if (dt && dtRows) {
    const top = plot.y + plot.h + valRowH
    addDataTable(node, model, dt, {
      headerTop: top,
      rowsTop: top + dtHeaderH,
      rowH: dtRowH,
      sizePx: dtSizePx,
      left: plot.x - Math.min(dtKeyW, plot.x - pad),
      plotX: plot.x,
      plotW: plot.w,
      nCols: n,
      colOf: (i) => i,
      textColor: dt.textColor ?? catLabelColor,
      measure,
      seriesColor,
      lineWidthPx: Math.max(1.5, ptToPx(2.25, vp.scale)),
      header: hCats,
    })
  }

  if (plot.h < 1) {
    node.bars = []
    delete node.picks
  }
  // legend order mirrors the series stacking: bottom-up (Series N first) unless a reversed
  // category axis put series 1 on top
  addSeriesLegend(
    node,
    model,
    box,
    plot,
    labelSizePx,
    measure,
    pad,
    seriesColor,
    !model.catAxis?.reversed,
    legendPadPx(vp),
  )
  return node
}

// ── Scatter charts (dual value axes) ───────────────────────────────────

function buildScatterNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const node = emptyChartNode(id, sourceId, box)
  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const yLabelsOff =
    !!model.valAxis?.hidden || !!model.valAxis?.tickLblHidden || !!model.valAxis?.tickLblGarbage
  const xLabelsOff =
    !!model.catAxis?.hidden || !!model.catAxis?.tickLblHidden || !!model.catAxis?.tickLblGarbage
  const style = (sizePx: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  })
  const measure = (text: string, sizePx: number) => metrics.measure(text, style(sizePx))
  const palette = chartPalette(model)
  const seriesColor = (i: number) =>
    model.series[i]?.color ?? palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!

  // Point sets: x defaults to indices 1..n; i keeps the source row (bubbleSizes align by it)
  const points = model.series.map((s) =>
    s.values
      .map((y, i) => ({ x: s.xValues?.[i] ?? i + 1, y, i }))
      .filter((p): p is { x: number; y: number; i: number } => p.x != null && p.y != null),
  )
  const allX = points.flat().map((p) => p.x)
  const allY = points.flat().map((p) => p.y)
  if (!allY.length) return null

  // Bubbles need axis headroom: PowerPoint widens auto ranges by ~half the largest
  // bubble's diameter (25% of the span × bubbleScale) so bubbles stay inside the plot
  const hasBubbles = model.series.some((s) => s.bubbleSizes?.length)
  const bubblePad = (lo: number, hi: number) =>
    hasBubbles ? ((hi - lo) * 0.25 * ((model.bubbleScale ?? 100) / 100)) / 2 : 0
  const xMin = arrayMin(allX, 0)
  const xMax = arrayMax(allX, 0)
  const yMin = arrayMin(allY, 0)
  const yMax = arrayMax(allY, 0)
  const xPad = bubblePad(xMin, xMax)
  const yPad = bubblePad(yMin, yMax)

  // The catAxis slot = the x axis (the engine dispatched by axPos)
  const xTicksR = ppTicks(
    model.catAxis?.min ?? xMin - (xMin < 0 ? xPad : 0),
    model.catAxis?.max ?? xMax + xPad,
    model.catAxis?.min == null,
    model.catAxis?.max == null,
    true,
  )
  const yTicksR = ppTicks(
    model.valAxis?.min ?? yMin - (yMin < 0 ? yPad : 0),
    model.valAxis?.max ?? yMax + yPad,
    model.valAxis?.min == null,
    model.valAxis?.max == null,
    true,
  )

  const pad = Math.max(4, box.w * 0.01)
  const legendPos = model.legendPos
  const legendH =
    legendPos === 't' || legendPos === 'b'
      ? seriesLegendBand(model, labelSizePx, measure, box.w, legendPadPx(vp)).h
      : 0
  const yLabelW = arrayMax(
    yTicksR.ticks.map((t) => measure(fmtNum(t), labelSizePx)),
    0,
  )
  // room for the axis titles: the Y one stands on its side left of the labels, the X one
  // lies under them
  const titleSizePx = labelSizePx
  const yTitleW = model.valAxis?.title ? titleSizePx * 1.2 + labelSizePx * 0.4 : 0
  const xTitleH = model.catAxis?.title ? titleSizePx * 1.2 + labelSizePx * 0.3 : 0
  const plotX = pad + yTitleW + yLabelW + 10
  const plotY = pad + (legendPos === 't' ? legendH + 4 : 0) + labelSizePx * 0.6
  // a legend at the right stands beside the plot, inside the chart
  const legendSideW =
    legendPos === 'r' && model.series.some((ser) => ser.name)
      ? arrayMax(
          model.series.map((ser) => measure(ser.name ?? '', labelSizePx)),
          0,
        ) +
        labelSizePx * 1.6 +
        8
      : 0
  const plotR = box.w - pad - labelSizePx * 0.7 - legendSideW
  const plotB = box.h - pad - labelSizePx * 1.5 - xTitleH - (legendPos === 'b' ? legendH : 0)
  const plot = {
    x: plotX,
    y: plotY,
    w: Math.max(plotR - plotX, 10),
    h: Math.max(plotB - plotY, 10),
  }

  const xOf = (v: number) =>
    plot.x + plot.w * ((v - xTicksR.min) / (xTicksR.max - xTicksR.min || 1))
  const yOf = (v: number) =>
    plot.y + plot.h * (1 - (v - yTicksR.min) / (yTicksR.max - yTicksR.min || 1))

  // Minor gridlines: five to a major step, never on a major line
  const minorsOf = (r: { min: number; max: number; ticks: number[] }): number[] => {
    const step = r.ticks.length > 1 ? (r.ticks[1]! - r.ticks[0]!) / 5 : 0
    if (step <= 0) return []
    const out: number[] = []
    for (let k = 1; r.min + k * step < r.max - step * 1e-6; k++)
      if (k % 5) out.push(r.min + k * step)
    return out
  }
  const yMinor = minorGridColor(model.valAxis, model)
  if (yMinor)
    for (const v of minorsOf(yTicksR))
      node.gridLines.push({
        x1: plot.x,
        y1: yOf(v),
        x2: plot.x + plot.w,
        y2: yOf(v),
        color: yMinor,
      })
  const xMinor = minorGridColor(model.catAxis, model)
  if (xMinor)
    for (const v of minorsOf(xTicksR))
      node.gridLines.push({
        x1: xOf(v),
        y1: plot.y,
        x2: xOf(v),
        y2: plot.y + plot.h,
        color: xMinor,
      })
  // Grid + ticks: y (horizontal grid) follows valAxis, x (vertical grid) follows the catAxis slot
  const yGrid = model.valAxis?.gridColor
  yTicksR.ticks.forEach((t) => {
    const y = yOf(t)
    if (yGrid && t !== yTicksR.min) {
      node.gridLines.push({
        x1: plot.x,
        y1: y,
        x2: plot.x + plot.w,
        y2: y,
        color: yGrid,
        ...(model.valAxis?.gridDash ? { dash: [4, 4] } : {}),
      })
    }
    if (yLabelsOff) return
    const text = fmtNum(t)
    node.labels.push({
      text,
      x: plot.x - 6 - measure(text, labelSizePx),
      y: y - labelSizePx * 0.55,
      fontSizePx: labelSizePx,
      color: labelColor,
    })
  })
  const xGrid = model.catAxis?.gridColor
  xTicksR.ticks.forEach((t) => {
    const x = xOf(t)
    if (xGrid && t !== xTicksR.min) {
      node.gridLines.push({
        x1: x,
        y1: plot.y,
        x2: x,
        y2: plot.y + plot.h,
        color: xGrid,
        ...(model.catAxis?.gridDash ? { dash: [4, 4] } : {}),
      })
    }
    if (xLabelsOff) return
    const text = fmtNum(t)
    node.labels.push({
      text,
      x: x - measure(text, labelSizePx) / 2,
      y: plot.y + plot.h + labelSizePx * 0.35,
      fontSizePx: labelSizePx,
      color: model.catAxis?.labelColor ?? labelColor,
    })
  })
  const axisColor = model.valAxis?.lineColor ?? model.catAxis?.lineColor ?? '#888888'
  const axisW = Math.max(1, ptToPx(1, vp.scale))
  const tickLen = majorTickLen(vp.scale)
  const foot = plot.y + plot.h
  if (axisLineDrawn(model.catAxis)) {
    node.axisLines.push({
      x1: plot.x,
      y1: foot,
      x2: plot.x + plot.w,
      y2: foot,
      color: axisColor,
      widthPx: axisW,
    })
    if (model.catAxis?.majorTickOut)
      for (const t of xTicksR.ticks) {
        const x = xOf(t)
        node.axisLines.push({
          x1: x,
          y1: foot,
          x2: x,
          y2: foot + tickLen,
          color: axisColor,
          widthPx: axisW,
        })
      }
  }
  if (axisLineDrawn(model.valAxis)) {
    node.axisLines.push({
      x1: plot.x,
      y1: plot.y,
      x2: plot.x,
      y2: foot,
      color: axisColor,
      widthPx: axisW,
    })
    if (model.valAxis?.majorTickOut)
      for (const t of yTicksR.ticks) {
        const y = yOf(t)
        node.axisLines.push({
          x1: plot.x,
          y1: y,
          x2: plot.x - tickLen,
          y2: y,
          color: axisColor,
          widthPx: axisW,
        })
      }
  }
  if (model.catAxis?.title) {
    const a = model.catAxis
    node.labels.push({
      text: a.title!,
      x: plot.x + (plot.w - measure(a.title!, titleSizePx)) / 2,
      y: box.h - pad - (legendPos === 'b' ? legendH : 0) - titleSizePx * 1.2,
      fontSizePx: titleSizePx,
      color: a.titleColor ?? labelColor,
      ...(a.titleBold ? { bold: true } : {}),
    })
  }
  if (model.valAxis?.title) {
    const a = model.valAxis
    node.labels.push({
      text: a.title!,
      x: pad,
      y: plot.y + plot.h / 2 + measure(a.title!, titleSizePx) / 2,
      fontSizePx: titleSizePx,
      color: a.titleColor ?? labelColor,
      ...(a.titleBold ? { bold: true } : {}),
      rotationDeg: -90,
    })
  }

  // Series: scatterStyle decides the line/marker defaults; an explicit series marker overrides
  const st = model.scatterStyle ?? 'lineMarker'
  const hasLine = st.startsWith('line') || st.startsWith('smooth')
  const smooth = st.startsWith('smooth')
  const defaultMarker = st !== 'line' && st !== 'smooth' && st !== 'none'
  const lineW = defaultLineWidthPx(model, vp.scale)
  const markerR = Math.max(2, ptToPx(3, vp.scale))
  // Bubble: largest bubble diameter = 25% of the smaller plot side × bubbleScale%; radius ∝ √size
  const maxBubbleSize = Math.max(
    ...model.series.flatMap((s) => (s.bubbleSizes ?? []).map((v) => Math.abs(v ?? 0))),
    0,
  )
  const maxBubbleR = (Math.min(plot.w, plot.h) * 0.25 * ((model.bubbleScale ?? 100) / 100)) / 2
  // a bubble series takes two rows of the chart data: its Y values, then its sizes
  let dataRow = 0
  model.series.forEach((ser, si) => {
    const color = seriesColor(si)
    const pts = points[si]!
    const bubbles = ser.bubbleSizes
    const showMarker = ser.marker ?? defaultMarker
    const flat: number[] = []
    const at: PickPoint[] = []
    // the "category name" of an X Y point is its X value
    const xNamed = {
      ...model,
      categories: ser.values.map((_, i) => fmtNum(ser.xValues?.[i] ?? i + 1)),
    }
    const row = dataRow
    dataRow += bubbles ? 2 : 1
    pts.forEach((p) => {
      const x = xOf(p.x)
      const y = yOf(p.y)
      flat.push(x, y)
      at.push({ x, y, pt: p.i })
      if (bubbles?.length && maxBubbleSize > 0) {
        const size = Math.abs(bubbles[p.i] ?? 0)
        if (size > 0) {
          const r =
            maxBubbleR *
            (model.bubbleSizeIsWidth ? size / maxBubbleSize : Math.sqrt(size / maxBubbleSize))
          const fill = ser.pointColors?.[p.i] ?? color
          if (ser.bubble3D) node.markers.push(...sphereDiscs(x, y, r, fill))
          else node.markers.push({ x, y, r, color: fill })
          ;(node.picks ??= []).push({ row, pt: p.i, px: x, py: y, r })
        }
      } else if (showMarker) node.markers.push({ x, y, r: markerR, color })
      const cellLab = ser.pointLabels?.[p.i]
      if (cellLab) {
        // PowerPoint's default bubble/scatter label slot: right of the point, centered
        const size = Math.abs(bubbles?.[p.i] ?? 0)
        const r =
          bubbles?.length && maxBubbleSize > 0 && size > 0
            ? maxBubbleR *
              (model.bubbleSizeIsWidth ? size / maxBubbleSize : Math.sqrt(size / maxBubbleSize))
            : markerR
        node.labels.push({
          text: cellLab,
          x: x + r + 4,
          y: y - labelSizePx * 0.55,
          fontSizePx: labelSizePx * 0.9,
          color: model.defaultTextColor ?? '#404040',
        })
      }
      const text =
        (ser.dataLabels ?? model.dataLabels)
          ? composeDataLabel(xNamed, si, p.i, fmtNum(round12(p.y)))
          : ''
      if (text) {
        // c:dLblPos r: right of the point and level with it; unsaid, above it
        const right = (pointLabelOverride(model, si, p.i)?.pos ?? model.dataLabelPos) === 'r'
        const size = Math.abs(bubbles?.[p.i] ?? 0)
        const reach =
          bubbles?.length && maxBubbleSize > 0 && size > 0
            ? maxBubbleR *
              (model.bubbleSizeIsWidth ? size / maxBubbleSize : Math.sqrt(size / maxBubbleSize))
            : markerR
        node.labels.push({
          text,
          x: right ? x + reach + 4 : x - measure(text, labelSizePx * 0.9) / 2,
          y: right ? y - labelSizePx * 0.55 : y - labelSizePx * 1.3,
          fontSizePx: labelSizePx * 0.9,
          color: model.defaultTextColor ?? '#404040',
        })
      }
    })
    const joined = hasLine && !ser.noLine && !bubbles?.length && flat.length >= 4
    if (!bubbles?.length)
      pickLine(node, row, at, {
        line: joined,
        widthPx: lineW,
        markerR: showMarker ? markerR : 0,
      })
    if (joined) {
      node.polylines.push({
        points: flat,
        color,
        widthPx: lineW,
        ...(smooth || ser.smooth ? { smooth: true } : {}),
      })
    }
  })

  addSeriesLegend(node, model, box, plot, labelSizePx, measure, pad, seriesColor)
  return node
}

// ── chartEx: funnel / sunburst ─────────────────────────────────────────

function buildFunnelNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const vals = model.series[0]?.values
  if (!vals?.length) return null
  const maxVal = arrayMax(vals.map((v) => Math.abs(v ?? 0)))
  if (maxVal <= 0) return null
  const node = emptyChartNode(id, sourceId, box)

  const labelSizePx = ptToPx(chartTextPt(model), vp.scale) * 0.9
  const style: RunStyle = {
    fontFamily: chartFont(model),
    fontSizePx: labelSizePx,
    bold: false,
    italic: false,
  }
  const measure = (text: string) => metrics.measure(text, style)
  const color = model.series[0]!.color ?? chartPalette(model)[0]!
  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)

  const labelW = arrayMax(
    model.categories.map((c) => measure(c)),
    0,
  )
  const plotX = pad + labelW + labelSizePx
  const plotW = box.w - plotX - pad
  const plotH = box.h - pad * 2
  const n = vals.length
  const slotH = plotH / n
  const gapFrac = (model.gapWidthPct ?? 6) / 100
  const barH = slotH / (1 + gapFrac)
  vals.forEach((v, i) => {
    const y = pad + i * slotH + (slotH - barH) / 2
    const cat = model.categories[i] ?? ''
    if (cat) {
      node.labels.push({
        text: cat,
        x: pad + labelW - measure(cat),
        y: y + barH / 2 - labelSizePx * 0.6,
        fontSizePx: labelSizePx,
        color: '#595959',
      })
    }
    if (v == null || v <= 0) return
    const w = (plotW * v) / maxVal
    node.bars.push({ x: plotX + (plotW - w) / 2, y, w, h: barH, color })
  })
  return node
}

function buildSunburstNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const sb = model.sunburst
  if (!sb) return null
  const node = emptyChartNode(id, sourceId, box)
  node.wedges = []

  // Tree of ancestor paths; every point is a terminal node at its own depth
  interface TNode {
    label: string
    depth: number
    value: number
    children: TNode[]
    point?: number
  }
  const root: TNode = { label: '', depth: 0, value: 0, children: [] }
  const depth = sb.levels.length
  const n = sb.sizes.length
  for (let i = 0; i < n; i++) {
    const size = Math.abs(sb.sizes[i] ?? 0)
    if (size <= 0) continue
    let cur = root
    for (let d = 0; d < depth; d++) {
      const label = sb.levels[depth - 1 - d]?.[i] ?? ''
      if (!label) break
      // Merge by label: a row that ended at this ancestor earlier is the same node
      let child = cur.children.find((c) => c.label === label)
      if (!child) {
        child = { label, depth: d + 1, value: 0, children: [] }
        cur.children.push(child)
      }
      child.value += size
      cur = child
    }
    cur.point ??= i
    cur.value ||= size
  }
  if (root.children.length === 0) return null
  root.value = root.children.reduce((a, c) => a + c.value, 0)
  // PowerPoint orders every node's children by value, largest first
  const sortRec = (t: TNode) => {
    t.children.sort((a, b) => b.value - a.value)
    t.children.forEach(sortRec)
  }
  sortRec(root)

  const labelSizePx = ptToPx(chartTextPt(model), vp.scale) * 0.8
  const style: RunStyle = {
    fontFamily: chartFont(model),
    fontSizePx: labelSizePx,
    bold: false,
    italic: false,
  }
  const measure = (text: string) => metrics.measure(text, style)
  const palette = chartPalette(model)
  // Branch colors by data order (not sorted order), matching the legend/palette sequence
  const rootColors = new Map<string, string>()
  const rootLvl = sb.levels[depth - 1] ?? []
  for (const label of rootLvl) {
    if (label && !rootColors.has(label))
      rootColors.set(label, palette[rootColors.size % palette.length]!)
  }

  const pad = Math.max(4, Math.min(box.w, box.h) * 0.02)
  const R = Math.max(Math.min(box.w, box.h) / 2 - pad, 5)
  const cx = box.w / 2
  const cy = box.h / 2
  const maxDepth = (t: TNode): number => Math.max(t.depth, ...t.children.map(maxDepth))
  const rings = Math.max(maxDepth(root), 1)
  const holeR = R * 0.2
  const ringT = (R - holeR) / rings

  const drawNode = (t: TNode, startDeg: number, sweepDeg: number, color: string) => {
    const override = t.point != null ? sb.pointColors?.[t.point] : undefined
    const fill = override ?? color
    // A fully transparent per-point fill (alpha 00) hides the segment entirely
    if (!(override != null && /^#[0-9A-F]{6}00$/i.test(override))) {
      node.wedges!.push({
        cx,
        cy,
        innerR: holeR + (t.depth - 1) * ringT,
        outerR: holeR + t.depth * ringT,
        startDeg,
        sweepDeg,
        color: fill,
      })
      const midR = holeR + (t.depth - 0.5) * ringT
      const midDeg = startDeg + sweepDeg / 2
      const w = measure(t.label)
      const arcLen = (Math.abs(sweepDeg) / 360) * 2 * Math.PI * midR
      if (t.label && w < arcLen * 0.9 && labelSizePx < ringT * 0.9) {
        // Tangential label, kept upright: rotate by the mid angle folded into [-90°, 90°]
        let rot = midDeg + 90
        while (rot > 90) rot -= 180
        while (rot < -90) rot += 180
        const rad = (rot * Math.PI) / 180
        const px = cx + midR * Math.cos((midDeg * Math.PI) / 180)
        const py = cy + midR * Math.sin((midDeg * Math.PI) / 180)
        node.labels.push({
          text: t.label,
          x: px - (w / 2) * Math.cos(rad) + (labelSizePx / 2) * Math.sin(rad),
          y: py - (w / 2) * Math.sin(rad) - (labelSizePx / 2) * Math.cos(rad),
          fontSizePx: labelSizePx,
          color: '#FFFFFF',
          rotationDeg: rot,
        })
      }
    }
    let a = startDeg
    for (const c of t.children) {
      const s = (c.value / t.value) * sweepDeg
      drawNode(c, a, s, t.depth === 0 ? (rootColors.get(c.label) ?? palette[0]!) : fill)
      a += s
    }
  }
  let a = -90
  for (const c of root.children) {
    const s = (c.value / root.value) * 360
    drawNode(c, a, s, rootColors.get(c.label) ?? palette[0]!)
    a += s
  }
  return node
}

// ── Radar charts ───────────────────────────────────────────────────────

function buildRadarNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const n = arrayMax(
    model.series.map((s) => s.values.length),
    model.categories.length,
  )
  if (n < 3) return null
  const allVals = model.series.flatMap((s) => s.values.filter((v): v is number => v != null))
  if (!allVals.length) return null
  const node = emptyChartNode(id, sourceId, box)

  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const catLabelColor = model.catAxis?.labelColor ?? labelColor
  const style = (sizePx: number): RunStyle => ({
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  })
  const measure = (text: string, sizePx: number) => metrics.measure(text, style(sizePx))
  const palette = chartPalette(model)
  const seriesColor = (i: number) =>
    model.series[i]?.color ?? palette[(model.series[i]?.paletteIdx ?? i) % palette.length]!

  const { min, max, ticks } = ppTicks(
    model.valAxis?.min ?? arrayMin(allVals, 0),
    model.valAxis?.max ?? arrayMax(allVals, 0),
    model.valAxis?.min == null,
    model.valAxis?.max == null,
    true,
  )

  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)
  const legendPos = model.legendPos
  const legendH =
    legendPos === 't' || legendPos === 'b'
      ? seriesLegendBand(model, labelSizePx, measure, box.w, legendPadPx(vp)).h
      : 0
  const maxCatW = arrayMax(
    model.categories.map((c) => measure(c, labelSizePx)),
    0,
  )
  const sideLegendW =
    legendPos === 'l' || legendPos === 'r' || legendPos === 'tr'
      ? arrayMax(
          model.series.map((s) => measure(s.name ?? '', labelSizePx)),
          0,
        ) +
        labelSizePx * 2.2
      : 0
  const plotW = box.w - pad * 2 - sideLegendW - maxCatW * 2
  const plotH = box.h - pad * 2 - legendH - labelSizePx * 2.4
  const R = Math.max(Math.min(plotW, plotH) / 2, 5)
  const cx = pad + maxCatW + plotW / 2 + (legendPos === 'l' ? sideLegendW : 0)
  const cy = pad + labelSizePx * 1.2 + (legendPos === 't' ? legendH : 0) + plotH / 2
  const plot = { x: cx - R, y: cy - R, w: R * 2, h: R * 2 }

  // Vertex directions: from 12 o'clock, clockwise
  const angleOf = (i: number) => -Math.PI / 2 + (i / n) * Math.PI * 2
  const rOf = (v: number) => (R * (v - min)) / (max - min || 1)
  const ptAt = (i: number, v: number): [number, number] => {
    const a = angleOf(i)
    const r = rOf(v)
    return [cx + Math.cos(a) * r, cy + Math.sin(a) * r]
  }

  // Grid rings (one n-gon per tick) + radial spokes
  const gridColor = model.valAxis?.gridColor ?? '#D9D9D9'
  for (const t of ticks) {
    if (t === min) continue
    const ring: number[] = []
    for (let i = 0; i < n; i++) ring.push(...ptAt(i, t))
    node.polylines.push({ points: ring, color: gridColor, widthPx: 1, closed: true })
  }
  for (let i = 0; i < n; i++) {
    const [x, y] = ptAt(i, max)
    node.gridLines.push({ x1: cx, y1: cy, x2: x, y2: y, color: gridColor })
  }

  // Value tick labels (along the 12 o'clock spoke)
  for (const t of ticks) {
    const [x, y] = ptAt(0, t)
    const text = fmtNum(t)
    node.labels.push({
      text,
      x: x - measure(text, labelSizePx) - 4,
      y: y - labelSizePx * 0.55,
      fontSizePx: labelSizePx * 0.9,
      color: labelColor,
    })
  }

  // Category labels (outside the vertices, alignment adjusted by direction)
  model.categories.forEach((cat, i) => {
    const a = angleOf(i)
    const lx = cx + Math.cos(a) * (R + labelSizePx * 0.5)
    const ly = cy + Math.sin(a) * (R + labelSizePx * 0.5)
    const w = measure(cat, labelSizePx)
    const alignX = Math.cos(a) > 0.3 ? lx : Math.cos(a) < -0.3 ? lx - w : lx - w / 2
    const alignY =
      Math.sin(a) > 0.3 ? ly : Math.sin(a) < -0.3 ? ly - labelSizePx : ly - labelSizePx * 0.55
    node.labels.push({
      text: cat,
      x: alignX,
      y: alignY,
      fontSizePx: labelSizePx,
      color: catLabelColor,
    })
  })

  // Series polygons
  const filled = model.radarStyle === 'filled'
  const markerDefault = model.radarStyle === 'marker'
  const lineW = Math.max(1.5, ptToPx(1.5, vp.scale))
  const markerR = Math.max(2, ptToPx(3, vp.scale))
  model.series.forEach((ser, si) => {
    const color = seriesColor(si)
    const flat: number[] = []
    const at: PickPoint[] = []
    for (let i = 0; i < n; i++) {
      const v = ser.values[i]
      if (v == null) continue
      const [x, y] = ptAt(i, v)
      flat.push(x, y)
      at.push({ x, y, pt: i })
      if (ser.marker ?? markerDefault) node.markers.push({ x, y, r: markerR, color })
    }
    // a filled radar is picked anywhere inside it: the part of the polygon nearer to each point
    if (filled && at.length >= 3)
      at.forEach((p, i) => {
        const l = at[(i + at.length - 1) % at.length]!
        const r = at[(i + 1) % at.length]!
        const poly = [
          cx,
          cy,
          (l.x + p.x) / 2,
          (l.y + p.y) / 2,
          p.x,
          p.y,
          (r.x + p.x) / 2,
          (r.y + p.y) / 2,
        ]
        ;(node.picks ??= []).push({ row: si, pt: p.pt, fill: 'series', poly })
      })
    pickLine(node, si, at, {
      line: at.length >= 3,
      widthPx: lineW,
      markerR: (ser.marker ?? markerDefault) ? markerR : 0,
      closed: true,
    })
    if (flat.length >= 6) {
      node.polylines.push({
        points: flat,
        color,
        widthPx: lineW,
        closed: true,
        ...(filled ? { fill: withAlpha(color, 0.4) } : {}),
      })
    }
  })

  addSeriesLegend(node, model, box, plot, labelSizePx, measure, pad, seriesColor)
  return node
}

// ── Surface (c:surfaceChart / c:surface3DChart) ────────────────────────

type SurfacePoint = [x: number, depth: number, value: number]

/** The part of a polygon on one side of a value level (points interpolate along x, depth, value) */
function clipAtValue(poly: SurfacePoint[], level: number, keepAbove: boolean): SurfacePoint[] {
  const inside = (p: SurfacePoint) => (keepAbove ? p[2] >= level : p[2] <= level)
  const out: SurfacePoint[] = []
  poly.forEach((a, i) => {
    const b = poly[(i + 1) % poly.length]!
    if (inside(a)) out.push(a)
    if (inside(a) !== inside(b)) {
      const t = (level - a[2]) / (b[2] - a[2])
      out.push([a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t, level])
    }
  })
  return out
}

/** Area of a polygon on the category-series plane; a sliver lying on a band boundary has none */
function flatArea(poly: SurfacePoint[]): number {
  let twice = 0
  poly.forEach((a, i) => {
    const b = poly[(i + 1) % poly.length]!
    twice += a[0] * b[1] - b[0] * a[1]
  })
  return Math.abs(twice) / 2
}

/** The stretch of the segment a→b inside each value band it passes through */
function segmentBands(
  a: SurfacePoint,
  b: SurfacePoint,
  ticks: number[],
): Array<{ band: number; from: SurfacePoint; to: SurfacePoint }> {
  const at = (t: number): SurfacePoint => [
    a[0] + (b[0] - a[0]) * t,
    a[1] + (b[1] - a[1]) * t,
    a[2] + (b[2] - a[2]) * t,
  ]
  const out: Array<{ band: number; from: SurfacePoint; to: SurfacePoint }> = []
  for (let band = 0; band < ticks.length - 1; band++) {
    const lo = ticks[band]!
    const hi = ticks[band + 1]!
    if (a[2] === b[2]) {
      // a level edge on a boundary belongs to the band above it, the top one excepted
      const last = band === ticks.length - 2
      if (a[2] >= lo && (a[2] < hi || (last && a[2] <= hi))) out.push({ band, from: a, to: b })
      continue
    }
    const t0 = Math.max(0, Math.min(1, (lo - a[2]) / (b[2] - a[2])))
    const t1 = Math.max(0, Math.min(1, (hi - a[2]) / (b[2] - a[2])))
    if (t0 !== t1) out.push({ band, from: at(Math.min(t0, t1)), to: at(Math.max(t0, t1)) })
  }
  return out
}

/**
 * A surface: the series are rows along the depth axis, the categories columns, and the
 * sheet between the values is coloured by the value band it passes through (one band per
 * major unit of the value axis, listed in the legend). c:surface3DChart is projected with
 * its c:view3D rotation, without perspective; c:surfaceChart is the view from above.
 */
function buildSurfaceNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const rows = model.series.length
  const cols = arrayMax(
    model.series.map((s) => s.values.length),
    model.categories.length,
  )
  if (rows < 2 || cols < 2 || !model.surface) return null
  const node = emptyChartNode(id, sourceId, box)
  node.paths = []
  const { threeD, wireframe } = model.surface

  const labelSizePx = ptToPx(model.valAxis?.labelSizePt ?? chartTextPt(model), vp.scale)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  const measure = (text: string) =>
    metrics.measure(text, {
      fontFamily: chartFont(model),
      fontSizePx: labelSizePx,
      bold: false,
      italic: false,
    })
  const allVals = model.series.flatMap((s) => s.values.filter((v): v is number => v != null))
  const { min, max, ticks } = ppTicks(
    model.valAxis?.min ?? arrayMin(allVals, 0),
    model.valAxis?.max ?? arrayMax(allVals, 0),
    model.valAxis?.min == null,
    model.valAxis?.max == null,
    false,
    undefined,
    true,
    model.valAxis?.majorUnit,
  )
  const palette = chartPalette(model)
  const bandColor = (band: number) => palette[band % palette.length]!
  const valueAt = (r: number, c: number) =>
    Math.min(max, Math.max(min, model.series[r]!.values[c] ?? 0))

  // legend: one entry per band; a column lists the highest band first, like the surface itself
  const legendPos = model.legendPos
  const bands = ticks.slice(0, -1).map((lo, band) => ({
    label: `${fmtNum(lo)}-${fmtNum(ticks[band + 1]!)}`,
    color: bandColor(band),
  }))
  const sw = labelSizePx * 0.5
  const itemW = (label: string) => sw + 4 + measure(label) + labelSizePx * 0.5
  const sideLegend = legendPos === 'l' || legendPos === 'r' || legendPos === 'tr'
  const sideLegendW = sideLegend
    ? arrayMax(
        bands.map((b) => itemW(b.label)),
        0,
      ) + 8
    : 0
  const rowLegendH = legendPos === 't' || legendPos === 'b' ? labelSizePx * 1.6 : 0

  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)
  const names = model.series.map((s) => s.name ?? '')
  const nameW = arrayMax(names.map(measure), 0)
  const tickW = arrayMax(
    ticks.map((t) => measure(fmtNum(t))),
    0,
  )
  const leftW = (threeD ? tickW : nameW) + 8
  const rightW = threeD ? nameW + 8 : 0
  const area = {
    x: pad + leftW + (legendPos === 'l' ? sideLegendW : 0),
    y: pad + (legendPos === 't' ? rowLegendH : 0) + labelSizePx * 0.5,
    w: box.w - pad * 2 - leftW - rightW - sideLegendW,
    h: box.h - pad * 2 - rowLegendH - labelSizePx * (threeD ? 2.6 : 2.1),
  }
  if (area.w < 10 || area.h < 10) return node

  // unit space: x across the categories, depth across the series, value up — each 0..1
  // a 3-D surface is seen through its c:view3D; the contour is the flat view from above
  const view = resolveView3D('surface', model.view3D)
  const HEIGHT = threeD && view.hPct != null ? view.hPct / 100 : 0.5
  // the cells of a 3-D surface are square on the floor at 100% depth
  const DEPTH = threeD
    ? Math.min(Math.max(((rows - 1) / (cols - 1)) * (view.depthPct / 100), 0.2), 3)
    : 1
  const ry = ((threeD ? model.surface.rotY : 0) * Math.PI) / 180
  const rx = ((threeD ? model.surface.rotX : 90) * Math.PI) / 180
  const eyeDist = threeD ? eyeDistance(view, 1, HEIGHT, DEPTH) : 0
  const raw = (x: number, d: number, v: number): [number, number, number] => {
    const x1 = (x - 0.5) * Math.cos(ry) + (d - 0.5) * DEPTH * Math.sin(ry)
    const z1 = -(x - 0.5) * Math.sin(ry) + (d - 0.5) * DEPTH * Math.cos(ry)
    const up = (v - 0.5) * HEIGHT
    const y1 = -(up * Math.cos(rx) + z1 * Math.sin(rx))
    if (!eyeDist) return [x1, y1, z1]
    const far = z1 * Math.cos(rx) - up * Math.sin(rx)
    const k = eyeDist / (eyeDist + far)
    return [x1 * k, y1 * k, far]
  }
  const corners = [0, 1].flatMap((x) => [0, 1].flatMap((d) => [0, 1].map((v) => raw(x, d, v))))
  const loX = arrayMin(corners.map((p) => p[0]))
  const hiX = arrayMax(corners.map((p) => p[0]))
  const loY = arrayMin(corners.map((p) => p[1]))
  const hiY = arrayMax(corners.map((p) => p[1]))
  // the view from above fills the plot; a rotated box keeps its proportions
  const sx = area.w / (hiX - loX || 1)
  const sy = area.h / (hiY - loY || 1)
  const scaleX = threeD ? Math.min(sx, sy) : sx
  const scaleY = threeD ? Math.min(sx, sy) : sy
  const offX = area.x + (area.w - (hiX - loX) * scaleX) / 2
  const offY = area.y + (area.h - (hiY - loY) * scaleY) / 2
  const project = (x: number, d: number, v: number): [number, number] => {
    const p = raw(x, d, v)
    return [offX + (p[0] - loX) * scaleX, offY + (p[1] - loY) * scaleY]
  }
  const norm = (v: number) => (v - min) / (max - min || 1)
  const screen = (p: SurfacePoint) => project(p[0], p[1], norm(p[2]))
  const colX = (c: number) => c / (cols - 1)
  const rowD = (r: number) => r / (rows - 1)

  const gridColor = model.valAxis?.gridColor ?? '#D9D9D9'
  const line = (a: [number, number], b: [number, number], color = gridColor) =>
    node.gridLines.push({ x1: a[0], y1: a[1], x2: b[0], y2: b[1], color })
  // the walls behind the surface and the floor edges in front of it
  const backD = raw(0.5, 1, 0.5)[2] >= raw(0.5, 0, 0.5)[2] ? 1 : 0
  const backX = raw(1, 0.5, 0.5)[2] >= raw(0, 0.5, 0.5)[2] ? 1 : 0
  if (threeD) {
    for (const t of ticks) {
      const v = norm(t)
      line(project(0, backD, v), project(1, backD, v))
      line(project(backX, 0, v), project(backX, 1, v))
    }
    for (const [x, d] of [
      [backX, backD],
      [1 - backX, backD],
      [backX, 1 - backD],
    ] as const)
      line(project(x, d, 0), project(x, d, 1))
    line(project(0, 1 - backD, 0), project(1, 1 - backD, 0))
    line(project(1 - backX, 0, 0), project(1 - backX, 1, 0))
  } else {
    node.plotRect = { x: area.x, y: area.y, w: area.w, h: area.h, borderColor: gridColor }
  }

  // far cells first, so a nearer part of the sheet covers what lies behind it
  const cells: Array<{ r: number; c: number; depth: number }> = []
  for (let r = 0; r < rows - 1; r++)
    for (let c = 0; c < cols - 1; c++)
      cells.push({ r, c, depth: raw(colX(c + 0.5), rowD(r + 0.5), 0.5)[2] })
  cells.sort((a, b) => b.depth - a.depth)
  const lineW = Math.max(0.75, ptToPx(0.75, vp.scale))
  const d = (pts: SurfacePoint[], close: boolean) =>
    pts
      .map(screen)
      .map((p, i) => `${i ? 'L' : 'M'} ${p[0].toFixed(2)} ${p[1].toFixed(2)}`)
      .join(' ') + (close ? ' Z' : '')
  for (const { r, c } of cells) {
    const quad: SurfacePoint[] = [
      [colX(c), rowD(r), valueAt(r, c)],
      [colX(c + 1), rowD(r), valueAt(r, c + 1)],
      [colX(c + 1), rowD(r + 1), valueAt(r + 1, c + 1)],
      [colX(c), rowD(r + 1), valueAt(r + 1, c)],
    ]
    const centre: SurfacePoint = [
      colX(c + 0.5),
      rowD(r + 0.5),
      quad.reduce((sum, p) => sum + p[2], 0) / 4,
    ]
    const triangles = quad.map((p, i): SurfacePoint[] => [p, quad[(i + 1) % 4]!, centre])
    for (const tri of triangles) {
      for (let band = 0; band < ticks.length - 1; band++) {
        const part = clipAtValue(clipAtValue(tri, ticks[band]!, true), ticks[band + 1]!, false)
        if (part.length < 3 || flatArea(part) < 1e-9) continue
        if (!wireframe) {
          const fill = bandColor(band)
          node.paths.push({ d: d(part, true), fill, stroke: fill, strokeWidthPx: 0.5 })
        } else if (!threeD) {
          // a contour in outline: the lines where the sheet crosses into the band above
          const level = ticks[band + 1]!
          if (band === ticks.length - 2) continue
          part.forEach((p, i) => {
            const q = part[(i + 1) % part.length]!
            if (p[2] !== level || q[2] !== level) return
            node.paths!.push({
              d: d([p, q], false),
              fill: 'transparent',
              stroke: bandColor(band + 1),
              strokeWidthPx: lineW,
            })
          })
        }
      }
    }
    if (!threeD) continue
    // the mesh: each cell edge takes the colour of the band it runs through
    quad.forEach((p, i) => {
      for (const seg of segmentBands(p, quad[(i + 1) % 4]!, ticks))
        node.paths!.push({
          d: d([seg.from, seg.to], false),
          fill: 'transparent',
          stroke: wireframe ? bandColor(seg.band) : shade(bandColor(seg.band), 0.75),
          strokeWidthPx: lineW,
        })
    })
  }

  const text = (label: string, x: number, y: number, color = labelColor) =>
    node.labels.push({ text: label, x, y, fontSizePx: labelSizePx, color })
  const catColor = model.catAxis?.labelColor ?? labelColor
  const frontD = 1 - backD
  const frontX = 1 - backX
  model.categories.slice(0, cols).forEach((cat, c) => {
    const [x, y] = project(colX(c), threeD ? frontD : 0, 0)
    text(cat, x - measure(cat) / 2, y + labelSizePx * (threeD ? 0.9 : 0.4), catColor)
  })
  names.forEach((name, r) => {
    if (!name) return
    if (threeD) {
      const [x, y] = project(frontX, rowD(r), 0)
      const right = project(frontX, 0.5, 0)[0] >= project(backX, 0.5, 0)[0]
      text(name, right ? x + 10 : x - 10 - measure(name), y - labelSizePx * 0.4, catColor)
    } else {
      const [x, y] = project(0, rowD(r), 0)
      text(name, x - 6 - measure(name), y - labelSizePx * 0.55, catColor)
    }
  })
  if (threeD) {
    // the value axis runs up the box edge that is leftmost on screen
    const edges = [0, 1].flatMap((x) =>
      [0, 1].map((dd) => ({ x, d: dd, at: project(x, dd, 0)[0] })),
    )
    const edge = edges.reduce((a, b) => (b.at < a.at ? b : a))
    for (const t of ticks) {
      const [x, y] = project(edge.x, edge.d, norm(t))
      const label = fmtNum(t)
      text(label, x - 5 - measure(label), y - labelSizePx * 0.55)
    }
  }

  if (legendPos) {
    const legendColor = model.legendColor ?? labelColor
    const entry = (b: (typeof bands)[number], x: number, y: number) => {
      node.swatches.push({
        x,
        y: y + labelSizePx * 0.3,
        w: sw,
        h: labelSizePx * 0.5,
        color: b.color,
      })
      text(b.label, x + sw + 4, y, legendColor)
    }
    if (sideLegend) {
      const x = legendPos === 'l' ? pad : box.w - pad - sideLegendW + 8
      let y = Math.max(pad, (box.h - bands.length * labelSizePx * 1.5) / 2)
      for (const b of [...bands].reverse()) {
        entry(b, x, y)
        y += labelSizePx * 1.5
      }
    } else {
      let x = Math.max((box.w - bands.reduce((sum, b) => sum + itemW(b.label), 0)) / 2, pad)
      const y = legendPos === 't' ? pad : box.h - pad - labelSizePx * 1.2
      for (const b of bands) {
        entry(b, x, y)
        x += itemW(b.label)
      }
    }
  }
  return node
}

// ── Shared helpers ─────────────────────────────────────────────────────

function emptyChartNode(id: string, sourceId: string, box: PlacedBox): ChartRenderNode {
  return {
    id,
    type: 'chart',
    box,
    sourceId,
    gridLines: [],
    axisLines: [],
    labels: [],
    bars: [],
    polylines: [],
    markers: [],
    swatches: [],
  }
}

/** Series legend (shared by the newer chart types; t/b centered horizontally, l/r/tr as a top-right column). */
function addSeriesLegend(
  node: ChartRenderNode,
  model: ChartModel,
  box: PlacedBox,
  plot: { x: number; y: number; w: number; h: number },
  labelSizePx: number,
  measure: (text: string, sizePx: number) => number,
  pad: number,
  seriesColor: (i: number) => string,
  reverse = false,
  bandPadPx?: number,
): void {
  const legendPos = model.legendPos
  if (!legendPos || !model.series.some((s) => s.name)) return
  const sw = labelSizePx * 0.5
  const items = (model.legendOrder ?? model.series.map((_, i) => i)).map((i) => ({
    label: model.series[i]?.name ?? '',
    color: seriesColor(i),
  }))
  if (reverse && !model.legendOrder) items.reverse()
  const itemWs = items.map((it) => sw + 4 + measure(it.label, labelSizePx) + labelSizePx * 0.5)
  const labelColor = model.valAxis?.labelColor ?? chartLabelDefault(model)
  if (legendPos === 't' || legendPos === 'b') {
    const band = seriesLegendBand(model, labelSizePx, measure, box.w)
    const total = itemWs.reduce((a, b) => a + b, 0)
    let x = Math.max((box.w - total) / 2, pad)
    let y = legendPos === 't' ? pad : box.h - pad - labelSizePx * 1.2
    const held =
      bandPadPx == null ? band.rows : legendRowsHeld(band.rows, labelSizePx, bandPadPx, box.h - pad)
    items.forEach((it, i) => {
      if (Math.floor(i / band.cols) >= held) return
      if (band.rows > 1)
        ({ x, y } = legendBandSpot(
          i,
          band,
          itemWs,
          labelSizePx,
          box,
          pad,
          legendPos === 't' ? pad : null,
        ))
      node.swatches.push({
        x,
        y: y + labelSizePx * 0.3,
        w: sw,
        h: labelSizePx * 0.5,
        color: it.color,
      })
      node.labels.push({
        text: it.label,
        x: x + sw + 4,
        y,
        fontSizePx: labelSizePx,
        color: model.legendColor ?? labelColor,
      })
      x += itemWs[i]!
    })
  } else {
    let y = plot.y
    const x = plot.x + plot.w + 8
    items.forEach((it) => {
      node.swatches.push({
        x,
        y: y + labelSizePx * 0.3,
        w: sw,
        h: labelSizePx * 0.5,
        color: it.color,
      })
      node.labels.push({
        text: it.label,
        x: x + sw + 4,
        y,
        fontSizePx: labelSizePx,
        color: model.legendColor ?? labelColor,
      })
      y += labelSizePx * 1.5
    })
  }
}

/** #RRGGBB(AA) → rgba() string (semi-transparent fill for filled radar charts). */
function withAlpha(hex: string, alpha: number): string {
  const t = (hex ?? '').trim()
  const m = /^#([0-9a-fA-F]{6})/.exec(t)
  if (!m) return t
  const v = parseInt(m[1]!, 16)
  return `rgba(${(v >> 16) & 255}, ${(v >> 8) & 255}, ${v & 255}, ${alpha})`
}

/**
 * Data range → ticks, mimicking PowerPoint/Excel automatic axes:
 * add 5% headroom to the data max, pick a step of 1/2/5×10^k (about 8 ticks max),
 * axis top = headroom value rounded up to a step multiple (e.g. max 24 → 30, 120 → 140, 715 → 800).
 */
function ppTicks(
  rawMin: number,
  rawMax: number,
  autoMin: boolean,
  autoMax: boolean,
  /** Legacy span/8 unit (horizontal value axes & scatter/radar keep PowerPoint's sparser ticks there) */
  legacy = false,
  /** Cap on the interval count (physical-axis-length rule); the unit only steps UP the 1/2/5 ladder */
  maxIntervals?: number,
  /** 3D axes: PowerPoint snaps to the data ceiling without the 5% headroom */
  noHeadroom = false,
  /** Explicit c:majorUnit: wins over the derived step and the interval cap */
  majorUnit?: number,
): { min: number; max: number; ticks: number[] } {
  let lo = autoMin ? Math.min(rawMin, 0) : rawMin
  let hi = rawMax
  if (hi <= lo) hi = lo + 1
  // 5% headroom (auto ends only)
  const span0 = hi - lo
  const hiT = autoMax && hi > 0 && !noHeadroom ? hi + span0 * 0.05 : hi
  const loT = autoMin && lo < 0 ? lo - span0 * 0.05 : lo
  // Degenerate explicit units (thousands of ticks) fall back to the derived step
  const unit = majorUnit && (hiT - loT) / majorUnit <= 200 ? majorUnit : undefined
  let step = unit ?? (legacy ? ppUnitLegacy((hiT - loT) / 8) : ppUnit(hiT - loT))
  if (maxIntervals && !unit) {
    while (Math.ceil((hiT - loT) / step) > maxIntervals) step = ppUnitUp(step)
  }
  if (autoMin) lo = Math.floor(loT / step) * step
  if (autoMax) hi = Math.ceil(hiT / step) * step
  const ticks: number[] = []
  for (let v = lo; v <= hi + step * 1e-6; v += step) ticks.push(round12(v))
  return { min: lo, max: hi, ticks }
}

/** Logarithmic value axis: one tick per power of the base; auto ends snap to the powers
 *  enclosing the positive data (PowerPoint: 9..960 on base 10 → 1, 10, 100, 1000). */
export function logTicks(
  posDataMin: number,
  dataMax: number,
  explicitMin: number | undefined,
  explicitMax: number | undefined,
  base: number,
): { min: number; max: number; ticks: number[] } {
  // log(1000)/log(10) = 2.999…: snap exponents with slack so exact powers stay put
  const lg = (v: number) => Math.log(v) / Math.log(base)
  // A data point near 1e308 overflows `base ** e` to Infinity, and on an
  // unguarded axis "Infinity <= Infinity" never terminates the tick loop
  // below (one hostile number then froze the slide forever). Clamp both ends
  // to finite values and cap the tick count.
  let lo =
    explicitMin && explicitMin > 0
      ? explicitMin
      : base **
        Math.floor(lg(Number.isFinite(posDataMin) && posDataMin > 0 ? posDataMin : 1) + 1e-9)
  if (!Number.isFinite(lo) || lo <= 0) lo = base
  let hi =
    explicitMax && explicitMax > lo && Number.isFinite(explicitMax)
      ? explicitMax
      : base ** Math.ceil(lg(Math.max(dataMax, lo * base)) - 1e-9)
  if (!Number.isFinite(hi) || hi <= lo) hi = Math.min(lo * base, Number.MAX_VALUE)
  if (!Number.isFinite(hi)) hi = Number.MAX_VALUE
  const ticks: number[] = []
  if (Math.abs(lg(lo) - Math.round(lg(lo))) > 1e-9) ticks.push(lo)
  // hi * (1 + 1e-9) itself overflows to Infinity when hi is MAX_VALUE, and
  // "base ** e <= Infinity" is always true — clamp the comparison bound too.
  const cap = Math.min(hi * (1 + 1e-9), Number.MAX_VALUE)
  for (let e = Math.ceil(lg(lo) - 1e-9); base ** e <= cap && ticks.length < MAX_LOG_TICKS; e++) {
    const v = base ** e
    // Past MAX_VALUE — and rounding (v * 1e12) would overflow too — the axis
    // ends at the last representable tick.
    if (!Number.isFinite(v)) break
    const tick = round12(v)
    if (!Number.isFinite(tick)) break
    ticks.push(tick)
  }
  // The axis still needs one anchor even when every decade rounded past the
  // numeric ceiling.
  if (!ticks.length) ticks.push(lo)
  return { min: lo, max: hi, ticks }
}

/** Hard ceiling for log-axis tick/minor generation: a finite axis has at most
 *  a few hundred decades even at base 2, so hitting this means the range was
 *  non-finite and the render must degrade instead of spin. */
const MAX_LOG_TICKS = 200

/** Minor positions of a log axis: 2..base-1 multiples of every decade inside the range. */
export function logMinors(min: number, max: number, base: number): number[] {
  const out: number[] = []
  // Same non-finite guard as logTicks: an infinite range made the decade loop
  // below run forever.
  if (!Number.isFinite(min) || !Number.isFinite(max) || min <= 0 || max <= min) return out
  const e0 = Math.floor(Math.log(min) / Math.log(base) + 1e-9)
  for (let e = e0; base ** e < max && out.length < MAX_LOG_TICKS * base; e++)
    for (let k = 2; k < base; k++) {
      const v = k * base ** e
      if (v > min * (1 + 1e-9) && v < max * (1 - 1e-9)) out.push(round12(v))
    }
  return out
}

/** Legacy 1/2/5 rounding of span/8 (kept for horizontal axes, where PowerPoint places
 *  sparser ticks than the vertical-axis rule below — measured: hbar range 8.6 → unit 2). */
function ppUnitLegacy(x: number): number {
  const exp = Math.floor(Math.log10(Math.max(x, 1e-12)))
  const f = x / 10 ** exp
  const nf = f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10
  return nf * 10 ** exp
}

/** Excel/PowerPoint major tick unit from the axis range (vertical value axes):
 *  p = 10^floor(log10(range)); range/p >= 5 → p, >= 2 → p/2, else p/5
 *  (5-10 intervals; e.g. range 89 → 10, 600 → 100; measured against PowerPoint). */
function ppUnit(range: number): number {
  const p = 10 ** Math.floor(Math.log10(Math.max(range, 1e-12)))
  const ratio = range / p
  return ratio >= 5 ? p : ratio >= 2 ? p / 2 : p / 5
}

/** How far apart, in label heights, the value labels of a 3-D stage stay at the least */
const TICK_LABEL_PITCH_EM = 1.3
const MAX_STAGE_INTERVALS = 10

/** Next unit down the 1/2/5x10^k ladder. */
function ppUnitDown(s: number): number {
  const exp = Math.floor(Math.log10(Math.max(s, 1e-12)) + 1e-9)
  const f = s / 10 ** exp
  return (f > 3.5 ? 2 : f > 1.5 ? 1 : 0.5) * 10 ** exp
}

/** Next unit up the 1/2/5x10^k ladder. */
function ppUnitUp(s: number): number {
  const exp = Math.floor(Math.log10(Math.max(s, 1e-12)))
  const f = s / 10 ** exp
  return (f < 1.5 ? 2 : f < 3.5 ? 5 : 10) * 10 ** exp
}

function round12(v: number): number {
  return Math.round(v * 1e12) / 1e12
}

/** Compose a data label: optional series/category name parts plus the value (c:showSerName/showCatName). */
/** Series-level c:dLbls/c:numFmt wins over the chart-level format. */
function labelFmt(model: ChartModel, si: number): string | undefined {
  return model.series[si]?.dataLabelFmt ?? model.dataLabelFmt ?? model.series[si]?.valFmt
}

/** Data-label box colors (point dLbl → series dLbls) with the text width the box wraps. */
function labelBoxOf(
  model: ChartModel,
  si: number,
  catIdx: number,
  textW: number,
): { fill?: string; stroke?: string; w?: number } {
  const s = model.series[si]
  const ov = s?.dLblOverrides?.find((o) => o.idx === catIdx)
  // a point's explicit a:noFill (null) clears the series box; absent inherits it
  const fill = ov && ov.fill !== undefined ? ov.fill : s?.dataLabelFill
  const stroke = ov && ov.border !== undefined ? ov.border : s?.dataLabelBorder
  if (!fill && !stroke) return {}
  return { ...(fill ? { fill } : {}), ...(stroke ? { stroke } : {}), w: textW }
}

function composeDataLabel(
  model: ChartModel,
  si: number,
  catIdx: number,
  valueText: string,
): string {
  const ov = pointLabelOverride(model, si, catIdx)
  if (ov?.hidden) return ''
  if (ov?.text != null) return ov.text
  const parts: string[] = []
  if (ov ? ov.ser : model.dataLabelSerName) parts.push(model.series[si]?.name ?? '')
  if (ov ? ov.cat : model.dataLabelCatName) parts.push(model.categories?.[catIdx] ?? '')
  if (ov ? ov.val || ov.pct : !model.dataLabelNoValue) parts.push(valueText)
  return parts.filter(Boolean).join(', ')
}

function pointLabelOverride(model: ChartModel, si: number, idx: number) {
  const ser = model.series[si]
  const ov = ser?.dLblOverrides?.find((o) => o.idx === idx)
  if (ov) return ov
  return ser?.dLblOnlyPoints ? { idx, hidden: true } : undefined
}

/** Tick number formatting: integers get thousands separators, decimals keep needed digits. */
/** Data-label number format: the common Excel numeric codes ('0', '#,##0', '0.0', '0%' …);
 *  anything fancier falls back to the plain short form. */
function fmtDataLabel(v: number, code: string | undefined): string {
  // "General" prints no thousands separator (PowerPoint: 173021, not 173,021)
  if (!code) return String(round12(v))
  const f = numberFormatParts(code)
  if (!f) return fmtNum(round12(v))
  const scaled = (f.pct ? v * 100 : v) / 1000 ** f.thousands
  const text = Number(Math.abs(scaled).toFixed(f.maxDec)).toLocaleString('en-US', {
    minimumFractionDigits: f.minDec,
    maximumFractionDigits: f.maxDec,
    useGrouping: f.grouped,
  })
  // the sign stands before the text a format writes ahead of its digits: -$120.0M
  const negative = scaled < 0 && /[1-9]/.test(text)
  return (negative ? '-' : '') + f.before + text + f.after
}

/**
 * The first section of a number format code, as far as a chart label needs it: the digits,
 * and the text written around them ($0.0"M", 0"%", #,##0 "units"). Null for a code that is
 * not a plain number (a date, an exponent, a fraction).
 */
function numberFormatParts(code: string): {
  before: string
  after: string
  /** Decimals always printed (0) and the most that are (0 and #) */
  minDec: number
  maxDec: number
  grouped: boolean
  pct: boolean
  thousands: number
} | null {
  let before = ''
  let after = ''
  let digits = ''
  let pct = false
  const text = (t: string) => {
    if (digits) after += t
    else before += t
  }
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]!
    if (ch === ';') break
    if (ch === '"') {
      const end = code.indexOf('"', i + 1)
      if (end < 0) return null
      text(code.slice(i + 1, end))
      i = end
    } else if (ch === '\\') text(code[++i] ?? '')
    else if (ch === '_' || ch === '*') i++
    else if (ch === '[') {
      const end = code.indexOf(']', i)
      if (end < 0) return null
      const currency = /^\[\$([^-\]]*)/.exec(code.slice(i, end + 1))
      if (currency) text(currency[1]!)
      i = end
    } else if ('#0,.'.includes(ch)) {
      if (after) return null
      digits += ch
    } else if (ch === '%') {
      pct = true
      text('%')
    } else if ('$€£¥ +-()/:'.includes(ch)) text(ch)
    else return null
  }
  const m = /^([#0,]*?[#0])(,*)(?:\.([#0]*))?(,*)$/.exec(digits)
  if (!m) return null
  return {
    before,
    after,
    minDec: (m[3] ?? '').replace(/#/g, '').length,
    maxDec: m[3]?.length ?? 0,
    grouped: m[1]!.includes(','),
    pct,
    thousands: m[2]!.length + m[4]!.length,
  }
}

function fmtNum(v: number): string {
  if (v === 0) return '0' // -0 from float tick accumulation would print "-0"
  if (Number.isInteger(v)) return v.toLocaleString('en-US')
  return String(v)
}

const CX_AXIS_TEXT = '#595959'
const CX_GRID = '#D9D9D9'
const CX_RULE = '#404040'

/** Value axis on the left, a slot per category along the bottom: the frame the column-like
 *  chartEx kinds share. Returns the plot rectangle and the value → y mapping. */
function columnFrame(
  node: ChartRenderNode,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
  cats: string[],
  lo: number,
  hi: number,
  rightLabels: string[] = [],
) {
  const sizePx = ptToPx(chartTextPt(model), vp.scale) * 0.9
  const style: RunStyle = {
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  }
  const measure = (text: string) => metrics.measure(text, style)
  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)
  const { min, max, ticks } = ppTicks(Math.min(lo, 0), Math.max(hi, 0), true, true)
  const tickText = ticks.map(fmtNum)
  const leftW = arrayMax(tickText.map(measure), 0) + sizePx * 0.5
  const rightW = rightLabels.length ? arrayMax(rightLabels.map(measure), 0) + sizePx * 0.5 : 0
  const plot = {
    x: pad + leftW,
    y: pad + sizePx * 0.6,
    w: Math.max(1, box.w - pad * 2 - leftW - rightW),
    h: Math.max(1, box.h - pad * 2 - sizePx * 2.2),
  }
  const y = (v: number) => plot.y + plot.h * (1 - (v - min) / (max - min || 1))
  ticks.forEach((t, i) => {
    const ty = y(t)
    node.gridLines.push({ x1: plot.x, y1: ty, x2: plot.x + plot.w, y2: ty, color: CX_GRID })
    node.labels.push({
      text: tickText[i]!,
      x: plot.x - sizePx * 0.5 - measure(tickText[i]!),
      y: ty - sizePx * 0.6,
      fontSizePx: sizePx,
      color: CX_AXIS_TEXT,
    })
  })
  rightLabels.forEach((text, i) => {
    const ty = plot.y + plot.h * (1 - i / Math.max(1, rightLabels.length - 1))
    node.labels.push({
      text,
      x: plot.x + plot.w + sizePx * 0.5,
      y: ty - sizePx * 0.6,
      fontSizePx: sizePx,
      color: CX_AXIS_TEXT,
    })
  })
  node.axisLines.push({
    x1: plot.x,
    y1: y(0),
    x2: plot.x + plot.w,
    y2: y(0),
    color: CX_GRID,
    widthPx: 1,
  })
  const slotW = plot.w / Math.max(1, cats.length)
  cats.forEach((cat, i) => {
    if (!cat) return
    const text = truncateToWidth(cat, slotW - 2, measure)
    node.labels.push({
      text,
      x: plot.x + slotW * (i + 0.5) - measure(text) / 2,
      y: plot.y + plot.h + sizePx * 0.5,
      fontSizePx: sizePx,
      color: CX_AXIS_TEXT,
    })
  })
  return { plot, y, slotW, sizePx, measure }
}

/** Width of a column in a slot for a gap given in percent of the column width */
const columnWidth = (slotW: number, gapPct: number) => slotW / (1 + gapPct / 100)

function buildWaterfallNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const vals = model.series[0]?.values
  if (!vals?.length) return null
  const totals = new Set(model.waterfall?.subtotals ?? [])
  // each point spans from the running total before it to the one after; a total starts at zero
  let run = 0
  const spans = vals.map((raw, i) => {
    const v = raw ?? 0
    const from = totals.has(i) ? 0 : run
    run = totals.has(i) ? v : run + v
    return { from, to: run, total: totals.has(i), v }
  })
  const ends = spans.flatMap((s) => [s.from, s.to])
  const node = emptyChartNode(id, sourceId, box)
  const cats = vals.map((_, i) => model.categories[i] ?? '')
  const f = columnFrame(node, model, box, vp, metrics, cats, arrayMin(ends, 0), arrayMax(ends, 0))
  const palette = chartPalette(model)
  const w = columnWidth(f.slotW, model.gapWidthPct ?? 50)
  spans.forEach((s, i) => {
    const x = f.plot.x + f.slotW * i + (f.slotW - w) / 2
    const top = f.y(Math.max(s.from, s.to))
    const h = Math.abs(f.y(s.from) - f.y(s.to))
    const color = s.total ? palette[2 % palette.length]! : palette[s.v < 0 ? 1 : 0]!
    node.bars.push({ x, y: top, w, h: Math.max(h, 1), color })
    if (i + 1 < spans.length) {
      const ly = f.y(s.to)
      node.gridLines.push({ x1: x + w, y1: ly, x2: x + f.slotW, y2: ly, color: CX_AXIS_TEXT })
    }
    if (model.dataLabels) {
      const text = fmtNum(s.v)
      node.labels.push({
        text,
        x: x + w / 2 - f.measure(text) / 2,
        y: s.v < 0 && !s.total ? top + h + f.sizePx * 0.1 : top - f.sizePx * 1.3,
        fontSizePx: f.sizePx,
        color: CX_AXIS_TEXT,
      })
    }
  })
  return node
}

/** Excel's automatic histogram bins: Scott's normal reference rule, 3.49·σ·n^(−1/3) wide */
export function histogramBins(
  values: number[],
  opts: { binWidth?: number; binCount?: number; closedRight: boolean },
): { labels: string[]; counts: number[] } {
  if (!values.length) return { labels: [], counts: [] }
  const min = arrayMin(values)
  const max = arrayMax(values)
  const n = values.length
  const mean = values.reduce((a, b) => a + b, 0) / n
  const sd = n > 1 ? Math.sqrt(values.reduce((a, v) => a + (v - mean) ** 2, 0) / (n - 1)) : 0
  // PowerPoint shows the automatic width at three significant digits (3.0029 → 3)
  let width = opts.binCount
    ? (max - min) / opts.binCount
    : (opts.binWidth ?? Number((3.49 * sd * Math.cbrt(1 / n)).toPrecision(3)))
  if (!(width > 0)) width = Math.max(max - min, 1)
  const count = Math.min(1000, Math.max(1, opts.binCount ?? Math.ceil((max - min) / width - 1e-9)))
  const counts: number[] = Array.from({ length: count }, () => 0)
  for (const v of values) {
    const pos = (v - min) / width
    // closed on the right: a value on an edge belongs to the bin below, the minimum to the first
    const raw = opts.closedRight ? Math.ceil(pos - 1e-9) - 1 : Math.floor(pos + 1e-9)
    counts[Math.min(count - 1, Math.max(0, raw))]! += 1
  }
  const edge = (k: number) => String(Math.round((min + k * width) * 100) / 100)
  const labels = counts.map((_, k) => {
    const open = opts.closedRight ? (k === 0 ? '[' : '(') : '['
    const close = opts.closedRight ? ']' : k === count - 1 ? ']' : ')'
    return `${open}${edge(k)}, ${edge(k + 1)}${close}`
  })
  return { labels, counts }
}

/** A Pareto's columns: one per category label (values summed), largest first */
export function paretoColumns(
  categories: string[],
  values: Array<number | null>,
): { labels: string[]; sums: number[]; cumulative: number[] } {
  const sums = new Map<string, number>()
  values.forEach((v, i) => {
    const key = categories[i] ?? ''
    sums.set(key, (sums.get(key) ?? 0) + (v ?? 0))
  })
  const sorted = [...sums.entries()].sort((a, b) => b[1] - a[1])
  const total = sorted.reduce((a, [, v]) => a + v, 0)
  let run = 0
  return {
    labels: sorted.map(([k]) => k),
    sums: sorted.map(([, v]) => v),
    cumulative: sorted.map(([, v]) => (total > 0 ? (run += v) / total : 0)),
  }
}

function buildBinnedNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const raw = model.series[0]?.values ?? []
  const pareto = model.kind === 'pareto' ? paretoColumns(model.categories, raw) : null
  const bins = pareto
    ? { labels: pareto.labels, counts: pareto.sums }
    : histogramBins(
        raw.filter((v): v is number => v != null),
        model.histogram ?? { closedRight: true },
      )
  if (!bins.counts.length) return null
  const node = emptyChartNode(id, sourceId, box)
  const pctLabels = pareto ? [0, 20, 40, 60, 80, 100].map((p) => `${p}%`) : []
  const f = columnFrame(
    node,
    model,
    box,
    vp,
    metrics,
    bins.labels,
    0,
    arrayMax(bins.counts, 0),
    pctLabels,
  )
  const palette = chartPalette(model)
  const w = columnWidth(f.slotW, model.gapWidthPct ?? 0)
  bins.counts.forEach((c, i) => {
    const top = f.y(Math.max(c, 0))
    node.bars.push({
      // a hairline apart, so touching bins still read as separate columns
      x: f.plot.x + f.slotW * i + (f.slotW - w) / 2 + 0.5,
      y: top,
      w: Math.max(1, w - 1),
      h: Math.max(1, f.y(0) - top),
      color: model.series[0]?.color ?? palette[0]!,
    })
  })
  if (pareto) {
    node.polylines.push({
      points: pareto.cumulative.flatMap((p, i) => [
        f.plot.x + f.slotW * (i + 0.5),
        f.plot.y + f.plot.h * (1 - p),
      ]),
      color: palette[1 % palette.length]!,
      widthPx: defaultLineWidthPx(model, vp.scale),
    })
  }
  return node
}

/** Quartiles the way Excel's box and whisker computes them: QUARTILE.EXC or QUARTILE.INC */
export function boxStats(sortedValues: number[], exclusive: boolean) {
  const n = sortedValues.length
  const at = (p: number) => {
    // 1-based rank; EXC ranks over n+1, INC over n−1
    const rank = exclusive ? p * (n + 1) : p * (n - 1) + 1
    const clamped = Math.min(n, Math.max(1, rank))
    const lo = Math.floor(clamped)
    const frac = clamped - lo
    const a = sortedValues[lo - 1]!
    const b = sortedValues[Math.min(n, lo + 1) - 1]!
    return a + (b - a) * frac
  }
  const q1 = at(0.25)
  const median = at(0.5)
  const q3 = at(0.75)
  const reach = (q3 - q1) * 1.5
  const inside = sortedValues.filter((v) => v >= q1 - reach && v <= q3 + reach)
  return {
    q1,
    median,
    q3,
    mean: sortedValues.reduce((a, b) => a + b, 0) / n,
    low: inside[0] ?? q1,
    high: inside[inside.length - 1] ?? q3,
    outliers: sortedValues.filter((v) => v < q1 - reach || v > q3 + reach),
  }
}

function buildBoxWhiskerNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const opt = model.boxWhisker ?? {
    exclusive: true,
    meanMarker: true,
    meanLine: false,
    outliers: true,
  }
  // a box per series and distinct category label, in order of first appearance
  const cats = [...new Set(model.series[0]?.values.map((_, i) => model.categories[i] ?? '') ?? [])]
  const boxes = model.series.map((ser) =>
    cats.map((cat) => {
      const obs = ser.values
        .filter((v, i): v is number => v != null && (model.categories[i] ?? '') === cat)
        .sort((a, b) => a - b)
      return obs.length ? { obs, ...boxStats(obs, opt.exclusive) } : null
    }),
  )
  const all = boxes.flatMap((row) => row.flatMap((b) => (b ? b.obs : [])))
  if (!all.length) return null
  const node = emptyChartNode(id, sourceId, box)
  const f = columnFrame(node, model, box, vp, metrics, cats, arrayMin(all), arrayMax(all))
  const palette = chartPalette(model)
  const groupW = columnWidth(f.slotW, model.gapWidthPct ?? 50)
  const w = groupW / model.series.length
  boxes.forEach((row, si) => {
    const color = model.series[si]?.color ?? palette[si % palette.length]!
    row.forEach((b, ci) => {
      if (!b) return
      const x = f.plot.x + f.slotW * ci + (f.slotW - groupW) / 2 + w * si + w * 0.1
      const bw = w * 0.8
      const mid = x + bw / 2
      const rule = (x1: number, y1: number, x2: number, y2: number) =>
        node.axisLines.push({ x1, y1, x2, y2, color: CX_RULE, widthPx: 1 })
      // the median and mean lie on the box: polylines are painted after the bars, axis lines before
      const mark = (x1: number, y1: number, x2: number, y2: number) =>
        node.polylines.push({ points: [x1, y1, x2, y2], color: CX_RULE, widthPx: 1 })
      node.bars.push({
        x,
        y: f.y(b.q3),
        w: bw,
        h: Math.max(1, f.y(b.q1) - f.y(b.q3)),
        color,
      })
      mark(x, f.y(b.median), x + bw, f.y(b.median))
      rule(mid, f.y(b.q3), mid, f.y(b.high))
      rule(mid, f.y(b.q1), mid, f.y(b.low))
      rule(mid - bw / 4, f.y(b.high), mid + bw / 4, f.y(b.high))
      rule(mid - bw / 4, f.y(b.low), mid + bw / 4, f.y(b.low))
      if (opt.meanLine) mark(x, f.y(b.mean), x + bw, f.y(b.mean))
      if (opt.meanMarker) {
        const arm = Math.max(2, f.sizePx * 0.25)
        const my = f.y(b.mean)
        mark(mid - arm, my - arm, mid + arm, my + arm)
        mark(mid - arm, my + arm, mid + arm, my - arm)
      }
      if (opt.outliers)
        for (const v of b.outliers)
          node.markers.push({ x: mid, y: f.y(v), r: Math.max(2, f.sizePx * 0.2), color })
    })
  })
  return node
}

interface TreemapItem {
  value: number
  x: number
  y: number
  w: number
  h: number
}

/** Squarified treemap: `items` (largest first) fill `rect` row by row along its shorter side,
 *  each row closed when adding the next item would worsen its worst aspect ratio. */
export function squarify<T extends { value: number }>(
  items: T[],
  rect: { x: number; y: number; w: number; h: number },
): Array<T & TreemapItem> {
  const out: Array<T & TreemapItem> = []
  const total = items.reduce((a, it) => a + it.value, 0)
  if (!(total > 0) || rect.w <= 0 || rect.h <= 0) return out
  const scale = (rect.w * rect.h) / total
  let { x, y, w, h } = rect
  let row: T[] = []
  const worst = (r: T[], side: number) => {
    const sum = r.reduce((a, it) => a + it.value * scale, 0)
    const max = Math.max(...r.map((it) => it.value * scale))
    const min = Math.min(...r.map((it) => it.value * scale))
    return Math.max((side * side * max) / (sum * sum), (sum * sum) / (side * side * min))
  }
  const flush = () => {
    const sum = row.reduce((a, it) => a + it.value * scale, 0)
    const side = Math.min(w, h)
    const thick = sum / side
    let off = 0
    for (const it of row) {
      const len = (it.value * scale) / thick
      out.push(
        w >= h
          ? { ...it, x, y: y + off, w: thick, h: len }
          : { ...it, x: x + off, y, w: len, h: thick },
      )
      off += len
    }
    if (w >= h) {
      x += thick
      w -= thick
    } else {
      y += thick
      h -= thick
    }
    row = []
  }
  for (const it of items.filter((i) => i.value > 0)) {
    const side = Math.min(w, h)
    if (row.length && worst([...row, it], side) > worst(row, side)) flush()
    row.push(it)
  }
  if (row.length) flush()
  return out
}

function buildTreemapNode(
  id: string,
  sourceId: string,
  model: ChartModel,
  box: PlacedBox,
  vp: Viewport,
  metrics: FontMetricsProvider,
): ChartRenderNode | null {
  const tm = model.sunburst
  if (!tm) return null
  const node = emptyChartNode(id, sourceId, box)
  const sizePx = ptToPx(chartTextPt(model), vp.scale) * 0.9
  const style: RunStyle = {
    fontFamily: chartFont(model),
    fontSizePx: sizePx,
    bold: false,
    italic: false,
  }
  const measure = (text: string) => metrics.measure(text, style)
  const pad = Math.max(6, Math.min(box.w, box.h) * 0.03)
  // a leaf's branch is its outermost ancestor; a flat chart makes every leaf its own branch
  const leaves = tm.sizes
    .map((size, i) => {
      const path = tm.levels.map((lvl) => lvl[i] ?? '').filter((t) => t !== '')
      return { value: size ?? 0, label: path[0] ?? '', branch: path[path.length - 1] ?? '', i }
    })
    .filter((leaf) => leaf.value > 0)
  if (!leaves.length) return null
  const byBranch = new Map<string, typeof leaves>()
  for (const leaf of leaves) byBranch.set(leaf.branch, [...(byBranch.get(leaf.branch) ?? []), leaf])
  const desc = <T extends { value: number }>(a: T, b: T) => b.value - a.value
  const branches = [...byBranch.entries()]
    .map(([name, kids], order) => ({
      name,
      kids,
      order,
      value: kids.reduce((a, k) => a + k.value, 0),
    }))
    .sort(desc)
  const palette = chartPalette(model)
  const area = { x: pad, y: pad, w: box.w - pad * 2, h: box.h - pad * 2 }
  for (const br of squarify(branches, area)) {
    const color = palette[br.order % palette.length]!
    for (const cell of squarify([...br.kids].sort(desc), br)) {
      node.bars.push({
        x: cell.x + 1,
        y: cell.y + 1,
        w: Math.max(1, cell.w - 2),
        h: Math.max(1, cell.h - 2),
        color: tm.pointColors?.[cell.i] ?? color,
      })
      if (cell.label && cell.h > sizePx * 1.6 && measure(cell.label) < cell.w - sizePx * 0.8) {
        node.labels.push({
          text: cell.label,
          x: cell.x + sizePx * 0.4,
          y: cell.y + sizePx * 0.3,
          fontSizePx: sizePx,
          color: '#FFFFFF',
        })
      }
    }
  }
  return node
}
