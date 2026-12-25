/**
 * 3.1/3.2 Konva canvas — renders one RenderSlide + selection/transform + text-edit triggering.
 */
import React, {
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
} from 'react'
import {
  Stage,
  Layer,
  Rect,
  Group,
  Transformer,
  Line,
  Arrow,
  Text,
  Circle,
  Path,
} from 'react-konva'
import type Konva from 'konva'
import type {
  RenderSlide,
  RenderNode,
  RenderFill,
  ShapeRenderNode,
  TableRenderNode,
  ChartRenderNode,
  PictureRenderNode,
  GroupRenderNode,
} from '@genoffice/pptx-render'
import { boxPivotProps, fillToKonva, isConnectorNode, isEditableText } from './konva-adapter'
import {
  tableCellAtPoint,
  tableCellOverlayBox,
  tableFrameHit,
  tableLocalPointFromStage,
} from './table-hit'
import { CANVAS_COLORS } from './canvas-colors'
import {
  canFoldGesture,
  commitGestureSize,
  foldGestureSize,
  rebaseGestureScale,
} from './resize-gesture'
import { textMirrorsBack } from '../shared/text-flip'
import { MotionPathDraw } from './MotionPathDraw'
import { MotionPathHandles } from './MotionPathHandles'
import { motionPathFromPx, type PathDrawKind, type PathPointMenuRow } from './motion-path-edit'
import { drawPendingLayers } from './konva-hit'
import {
  chartPickAt,
  nextChartSelection,
  pickHandles,
  pickedMarks,
  type ChartSelection,
} from './chart-pick'
import { tableGridlineSegments } from './table-gridlines'
import { cellAt, cellsInRange, type TableRange } from './table-range'
import { EDGE_GRIP_PX, isPromptPlaceholder, textHitAtPoint } from './text-hit-area'
import type { EditCaret, EditPointsState } from './action-context'
import {
  computeSnap,
  computeSpacingSnap,
  type SnapTarget,
  type Guide,
  type SpacingIndicator,
} from './snap'
import { NodeBody, StaticNode } from './NodeBody'
import { ZOOM_PREVIEW_EVENT } from './zoom-preview'
import { useI18n } from './i18n/locale'
import {
  defaultDrawSize,
  isLineDrawKind,
  isStraightLineKind,
  resolveDrawRect,
  type DrawRect,
} from './draw-shape'
import { shapePreviewPath } from './components/gallery-previews'
import { adjustHandleSpecs } from './adjust-handles'
import {
  insertVertex,
  moveControl,
  moveVertex,
  nearestOnPath,
  shapeToEditablePath,
  toSvgPath,
  vertices,
  type PathCmd,
} from './edit-points'
import {
  isDuplicateDragModifier,
  isMac,
  isSnapOverrideModifier,
  isToggleModifier,
} from './platform-modifiers'
import { constrainAxis } from './drag-axis-lock'
import { dblClickActionFor } from './dblclick-action'
import { findOnSlide, isEnterable, memberAt, memberOnSlide, pickFor } from './group-members'
import type { ContextTab } from './components/context-tabs'
import {
  diagramOf,
  emptySmartArtLines,
  emptySmartArtNodes,
  samePath,
  smartArtNodeAt,
  type SmartArtPick,
} from './smartart-design'
import { emptySlotAt, PICTURE_ICON_BOX, PICTURE_ICON_PATH, slotIconBox } from './smartart-picture'

/** Luminance (0..1) + alpha (0..1) pair — the unit the background-darkness composite works in. */
type LumAlpha = { lum: number; alpha: number }

/** Perceived luminance and alpha of a CSS color (#rgb/#rrggbb[aa]/rgb[a]()); null when
 * unparseable. Alpha must survive parsing: a transparent full-page overlay otherwise
 * reads as its base color and flips the chrome to white on a white slide. */
function colorLumAlpha(color: string): LumAlpha | null {
  const c = color.trim()
  let r: number, g: number, b: number
  let a = 1
  const hex6 = /^#([0-9a-f]{6})([0-9a-f]{2})?/i.exec(c)
  const hex3 = /^#([0-9a-f]{3})$/i.exec(c)
  const rgb = /^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+%?))?/i.exec(c)
  if (hex6) {
    r = parseInt(hex6[1]!.slice(0, 2), 16)
    g = parseInt(hex6[1]!.slice(2, 4), 16)
    b = parseInt(hex6[1]!.slice(4, 6), 16)
    if (hex6[2]) a = parseInt(hex6[2], 16) / 255
  } else if (hex3) {
    r = parseInt(hex3[1]![0]! + hex3[1]![0]!, 16)
    g = parseInt(hex3[1]![1]! + hex3[1]![1]!, 16)
    b = parseInt(hex3[1]![2]! + hex3[1]![2]!, 16)
  } else if (rgb) {
    r = Number(rgb[1])
    g = Number(rgb[2])
    b = Number(rgb[3])
    if (rgb[4]) a = rgb[4].endsWith('%') ? Number(rgb[4].slice(0, -1)) / 100 : Number(rgb[4])
  } else {
    return null
  }
  if (!Number.isFinite(a)) a = 1
  return {
    lum: (0.299 * r + 0.587 * g + 0.114 * b) / 255,
    alpha: Math.max(0, Math.min(1, a)),
  }
}

/** Alpha-weighted average luminance + mean coverage of an image (8×8 downsample), cached
 * per element; null while not loaded. Transparent pixels must not count as black — a
 * mostly-transparent decor PNG is (near-)invisible, not a dark background. */
const imageLumCache = new WeakMap<HTMLImageElement, LumAlpha | null>()
function imageLumAlpha(img: HTMLImageElement | undefined): LumAlpha | null {
  if (!img || !img.complete || !img.naturalWidth) return null
  const hit = imageLumCache.get(img)
  if (hit !== undefined) return hit
  let out: LumAlpha | null
  try {
    const c = document.createElement('canvas')
    c.width = 8
    c.height = 8
    const ctx = c.getContext('2d')!
    ctx.drawImage(img, 0, 0, 8, 8)
    const d = ctx.getImageData(0, 0, 8, 8).data
    let sum = 0
    let cover = 0
    for (let i = 0; i < d.length; i += 4) {
      const a = d[i + 3]! / 255
      sum += ((0.299 * d[i]! + 0.587 * d[i + 1]! + 0.114 * d[i + 2]!) / 255) * a
      cover += a
    }
    out = cover > 0 ? { lum: sum / cover, alpha: cover / (d.length / 4) } : { lum: 1, alpha: 0 }
  } catch {
    out = null // tainted canvas etc. — treat as unknown
  }
  imageLumCache.set(img, out)
  return out
}

/** Luminance/alpha of a render fill; gradients alpha-weight their stops, images sample the bitmap. */
function fillLumAlpha(fill: RenderFill, images: Map<string, HTMLImageElement>): LumAlpha | null {
  if (fill.kind === 'solid') return colorLumAlpha(fill.color)
  if (fill.kind === 'gradient') {
    const stops = fill.stops
      .map((s) => colorLumAlpha(s.color))
      .filter((v): v is LumAlpha => v != null)
    if (!stops.length) return null
    const cover = stops.reduce((acc, s) => acc + s.alpha, 0)
    return {
      lum: cover > 0 ? stops.reduce((acc, s) => acc + s.lum * s.alpha, 0) / cover : 1,
      alpha: cover / stops.length,
    }
  }
  if (fill.kind === 'image') {
    const la = imageLumAlpha(fill.dataUrl ? images.get(fill.dataUrl) : undefined)
    return la && { lum: la.lum, alpha: la.alpha * (fill.alpha ?? 1) }
  }
  return null
}

/** Whether the slide's effective background is dark (selection chrome flips to white on it).
 * The slide background, full-page master/layout decorations and background-flagged elements
 * composite bottom-up, each blended by its alpha over an assumed light page — so a
 * transparent or lightly-tinted overlay can't flip the verdict with its base color, while
 * an opaque or heavy dark scrim still does. Unknown layers (unloaded images, unparseable
 * colors) are skipped and keep whatever is below. */
function slideBackgroundIsDark(slide: RenderSlide, images: Map<string, HTMLImageElement>): boolean {
  let lum: number | null = null
  const blend = (la: LumAlpha | null) => {
    if (!la || la.alpha <= 0) return
    lum = la.alpha >= 1 ? la.lum : la.lum * la.alpha + (lum ?? 1) * (1 - la.alpha)
  }
  const tol = 2
  const coversPage = (n: RenderNode, ox: number, oy: number): boolean =>
    !n.box.rotationDeg &&
    ox + n.box.x <= tol &&
    oy + n.box.y <= tol &&
    ox + n.box.x + n.box.w >= slide.widthPx - tol &&
    oy + n.box.y + n.box.h >= slide.heightPx - tol
  // Group children are in group-local coords; a master plate nested in a decoration group
  // still paints the page, so walk into covering groups with the group's offset applied.
  const visit = (nodes: RenderNode[], ox: number, oy: number, inherited: boolean) => {
    for (const n of nodes) {
      const flagged = inherited || !!n.background || !!n.decoration
      if (!n.background && !(flagged && coversPage(n, ox, oy))) continue
      if (n.type === 'group') {
        if (!n.box.rotationDeg)
          visit((n as GroupRenderNode).children, ox + n.box.x, oy + n.box.y, true)
        continue
      }
      if (n.type === 'picture') {
        const pic = n as PictureRenderNode
        const la = imageLumAlpha(pic.dataUrl ? images.get(pic.dataUrl) : undefined)
        blend(la && { lum: la.lum, alpha: la.alpha * (pic.opacity ?? 1) })
      } else if (n.type === 'shape' || n.type === 'text') {
        blend(fillLumAlpha((n as ShapeRenderNode).fill, images))
      }
    }
  }
  blend(fillLumAlpha(slide.background, images))
  visit(slide.nodes, 0, 0, false)
  return (lum ?? 1) < 0.5
}

/** Whether the slide looks dark UNDER a specific region: composite the slide background
 * plus every node whose box overlaps the region, bottom-up in z-order, each blended by
 * alpha × the fraction of the region it covers. The page-average verdict fails the most
 * common template — a colored page with a white content plate: a text box ON the plate
 * needs dark chrome even though the page itself is dark. Rotation is
 * approximated by the unrotated box; tables blend their cell fills (the cell-edit overlay
 * samples one cell), charts their chart-space and plot-area fills; unknown layers
 * (unloaded images) are skipped and keep whatever is below. */
function regionIsDark(
  slide: RenderSlide,
  images: Map<string, HTMLImageElement>,
  region: { x: number; y: number; w: number; h: number },
): boolean {
  const area = region.w * region.h
  if (!(area > 0)) return slideBackgroundIsDark(slide, images)
  let lum: number | null = null
  const blend = (la: LumAlpha | null, cover: number) => {
    if (!la || la.alpha <= 0 || cover <= 0) return
    const a = Math.min(1, la.alpha * cover)
    lum = a >= 1 ? la.lum : la.lum * a + (lum ?? 1) * (1 - a)
  }
  const coverage = (x: number, y: number, w: number, h: number): number => {
    const ix = Math.max(0, Math.min(x + w, region.x + region.w) - Math.max(x, region.x))
    const iy = Math.max(0, Math.min(y + h, region.y + region.h) - Math.max(y, region.y))
    return (ix * iy) / area
  }
  // Group children are in group-local coords (same walk as slideBackgroundIsDark)
  const visit = (nodes: RenderNode[], ox: number, oy: number) => {
    for (const n of nodes) {
      const cover = coverage(ox + n.box.x, oy + n.box.y, n.box.w, n.box.h)
      // a rotated table's cells can lie outside its unrotated box; they gate themselves below
      if (cover <= 0 && n.type !== 'table') continue
      if (n.type === 'group') {
        if (!n.box.rotationDeg) visit((n as GroupRenderNode).children, ox + n.box.x, oy + n.box.y)
        continue
      }
      if (n.type === 'picture') {
        const pic = n as PictureRenderNode
        const la = imageLumAlpha(pic.dataUrl ? images.get(pic.dataUrl) : undefined)
        blend(la && { lum: la.lum, alpha: la.alpha * (pic.opacity ?? 1) }, cover)
      } else if (n.type === 'shape' || n.type === 'text') {
        blend(fillLumAlpha((n as ShapeRenderNode).fill, images), cover)
      } else if (n.type === 'table') {
        const tbl = n as TableRenderNode
        if (tbl.bgFill && cover > 0) blend(fillLumAlpha(tbl.bgFill, images), cover)
        // same placement as the cell-edit overlay, so a rotated or flipped table samples the edited cell
        const placed = { ...n.box, x: ox + n.box.x, y: oy + n.box.y }
        for (const c of tbl.cells) {
          const cb = tableCellOverlayBox(placed, c)
          blend(fillLumAlpha(c.fill, images), coverage(cb.x, cb.y, cb.w, cb.h))
        }
      } else if (n.type === 'chart') {
        const chart = n as ChartRenderNode
        if (chart.bgFill) blend(fillLumAlpha(chart.bgFill, images), cover)
        const plot = chart.plotRect
        if (plot?.fill) {
          const px = ox + n.box.x + plot.x
          const py = oy + n.box.y + plot.y
          blend(fillLumAlpha(plot.fill, images), coverage(px, py, plot.w, plot.h))
        }
      }
    }
  }
  blend(fillLumAlpha(slide.background, images), 1)
  visit(slide.nodes, 0, 0)
  return (lum ?? 1) < 0.5
}

/** Selection/edit chrome color: white on dark backgrounds, near-black otherwise (shared
 * with the text-edit overlay so the edit frame matches the selection frame). With a
 * region (the selection's bounding box in slide px) the verdict samples what is actually
 * painted under it; without one it falls back to the whole-page verdict. */
export function selectionChromeColor(
  slide: RenderSlide,
  images: Map<string, HTMLImageElement>,
  region?: { x: number; y: number; w: number; h: number } | null,
): string {
  const dark = region ? regionIsDark(slide, images, region) : slideBackgroundIsDark(slide, images)
  return dark ? '#ffffff' : '#232425'
}

/** PowerPoint-style rotate handle: white disc with a clockwise circular arrow.
 * Rendered once to an offscreen canvas (4× for retina) and applied to the
 * Transformer's `rotater` anchor as a fill pattern (Konva anchors are Rects). */
const ROTATER_SIZE = 19
let rotaterIcon: HTMLCanvasElement | null = null
function getRotaterIcon(): HTMLCanvasElement {
  if (rotaterIcon) return rotaterIcon
  const k = 4
  const s = ROTATER_SIZE * k
  const c = document.createElement('canvas')
  c.width = s
  c.height = s
  const ctx = c.getContext('2d')!
  const mid = s / 2
  // disc: white fill + selection-color rim (~0.85px at final size, matching the frame hairline)
  ctx.beginPath()
  ctx.arc(mid, mid, mid - k, 0, Math.PI * 2)
  ctx.fillStyle = '#ffffff'
  ctx.fill()
  ctx.lineWidth = k * 0.85
  ctx.strokeStyle = '#232425'
  ctx.stroke()
  // circular arrow: 300° arc with the gap at 12 o'clock (canvas angles grow clockwise)
  const r = mid * 0.46
  const end = (Math.PI * 4) / 3 // 240°, upper-left — the arrowhead end
  ctx.beginPath()
  ctx.arc(mid, mid, r, -Math.PI / 3, end)
  ctx.lineWidth = 1.4 * k
  ctx.lineCap = 'round'
  ctx.stroke()
  // arrowhead at the 240° end, pointing along the clockwise tangent (up-right, into the gap)
  const ex = mid + r * Math.cos(end)
  const ey = mid + r * Math.sin(end)
  const tx = -Math.sin(end)
  const ty = Math.cos(end)
  const len = 2.7 * k
  const half = 1.75 * k
  ctx.beginPath()
  ctx.moveTo(ex + tx * len, ey + ty * len)
  ctx.lineTo(ex - ty * half, ey + tx * half)
  ctx.lineTo(ex + ty * half, ey - tx * half)
  ctx.closePath()
  ctx.fillStyle = '#232425'
  ctx.fill()
  rotaterIcon = c
  return c
}

const setStageCursor = (e: Konva.KonvaEventObject<Event>, cursor: string) => {
  const st = e.target.getStage()
  if (st) st.container().style.cursor = cursor
}

/** Hover cursor for the rotate anchor: the same clockwise-arrow glyph as the
 * handle, black with a white halo so it stays readable on any background
 * (replaces Konva's default crosshair). The canvas is scaled with a CSS
 * transform, which does not scale cursors, so callers pass the on-screen
 * handle size (ROTATER_SIZE × zoom) × 1.3; hotspot at the image center. */
function makeRotateCursor(sizePx: number): string {
  const size = Math.max(10, Math.round(sizePx))
  const arc = 'M16 5.07A8 8 0 1 1 8 5.07'
  const head = 'M11.64 2.97L9.35 7.41L6.65 2.73Z'
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 24 24">` +
    '<g fill="none" stroke-linecap="round">' +
    `<path d="${arc}" stroke="#fff" stroke-width="5.5"/>` +
    `<path d="${head}" fill="#fff" stroke="#fff" stroke-width="3" stroke-linejoin="round"/>` +
    `<path d="${arc}" stroke="#232425" stroke-width="2.4"/>` +
    `<path d="${head}" fill="#232425"/>` +
    '</g></svg>'
  const hot = Math.floor(size / 2)
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}") ${hot} ${hot}, crosshair`
}

/** Restyle the Transformer's rotate anchor from the default square into the rotate icon.
 * `size` is in canvas px (the caller applies zoom compensation and low-zoom shrinking). */
function styleRotaterAnchor(anchor: Konva.Rect, size: number): void {
  if (!anchor.hasName('rotater')) return
  anchor.setAttrs({
    width: size,
    height: size,
    offsetX: size / 2,
    offsetY: size / 2,
    cornerRadius: size / 2,
    strokeEnabled: false,
    fillPriority: 'pattern',
    fillPatternImage: getRotaterIcon(),
    fillPatternRepeat: 'no-repeat',
    fillPatternScale: { x: size / (ROTATER_SIZE * 4), y: size / (ROTATER_SIZE * 4) },
  })
}

/** Find a node by sourceId (top level + recursively inside groups; while editing inside a group the selection may contain children). */
function findNodeDeep(nodes: RenderNode[], id: string): RenderNode | undefined {
  for (const n of nodes) {
    if (n.sourceId === id) return n
    if (n.type === 'group') {
      const c = findNodeDeep((n as GroupRenderNode).children, id)
      if (c) return c
    }
  }
  return undefined
}

export interface SlideCanvasHandle {
  /** Start dragging a node from a press that landed outside the stage (the text-edit overlay's frame). */
  startNodeDrag: (sourceId: string, ev: MouseEvent) => void
}

interface Props {
  ref?: React.Ref<SlideCanvasHandle>
  slide: RenderSlide
  selectedIds: string[]
  onSelect: (sourceId: string | null, additive?: boolean) => void
  /** caret = viewport coordinates of the double-click (editor places the caret/selects the word there; defaults to caret at end) */
  onEditText: (sourceId: string, caret?: EditCaret) => void
  /** preview=true: live preview commit during drag (not added to undo history, see EditTransformOp.preview);
   * groupId: geometry commit for a member while editing inside that top-level group (box is in the px of the group the member sits in) */
  onTransform: (
    sourceId: string,
    box: { x: number; y: number; w: number; h: number; rotationDeg: number },
    preview?: boolean,
    groupId?: string,
  ) => void
  /** Double-click a table cell: row/col are model coordinates */
  onEditTableCell: (sourceId: string, row: number, col: number) => void
  /** The cells picked in the selected table (drawn highlighted), and the pick/extend callback */
  tableRange?: TableRange | null
  onTableRange?: (range: TableRange | null) => void
  /** The series or data point picked inside the selected chart, and the pick callback */
  chartPick?: ChartSelection | null
  onChartPick?: (pick: ChartSelection | null) => void
  /** View Gridlines: dashed lines along the cell edges that have no border */
  tableGridlines?: boolean
  /** Double-click an audio/video element: trigger the playback overlay */
  onPlayMedia?: (sourceId: string) => void
  /** Double-click on an embedded object (OLE): open its file */
  onOpenObject?: (sourceId: string) => void
  /** double-click on a real diagram: its items are edited as text */
  /** `at`: where in the diagram the double-click fell (group-local px) */
  onEditSmartArt?: (sourceId: string, path?: number[], at?: { x: number; y: number }) => void
  /** the item picked inside the selected diagram */
  smartArtPick?: SmartArtPick | null
  onSmartArtPick?: (pick: SmartArtPick | null) => void
  /** a click on the icon of an empty picture place of the selected diagram */
  onSmartArtPicture?: (sourceId: string, path?: number[]) => void
  /** Double-click a non-text object: activate its contextual ribbon tab */
  onOpenContextTab?: (tab: ContextTab, formatPane?: boolean, sourceId?: string) => void
  /** Right-click: hit element gives sourceId, blank area gives null; table hits include cell model coordinates */
  onContextMenu: (
    sourceId: string | null,
    clientX: number,
    clientY: number,
    cell?: { row: number; col: number },
  ) => void
  /** Drag to resize a column (col is the tc index, wPx is the column's new width in slide px) */
  onTableColResize: (sourceId: string, col: number, wPx: number) => void
  onTableRowResize?: (sourceId: string, row: number, hPx: number) => void
  images: Map<string, HTMLImageElement>
  /** Element/cell currently edited in the DOM overlay: canvas skips drawing its text (avoids ghosting under the overlay) */
  editingText?: { sourceId: string; cell?: { row: number; col: number } } | null
  /** Canvas CSS zoom (App's zoom): screen-distance semantics such as drag thresholds must be converted back to canvas coordinates */
  zoom?: number
  /** Rubber-band selection (drag a rectangle on blank area): set of elements fully inside the rectangle */
  onMarqueeSelect?: (sourceIds: string[]) => void
  /** Ctrl+drag (Option+drag on mac) duplicate: originals snap back, copies are created at the drop offset (dx/dy in slide px) */
  onDuplicateTo?: (sourceIds: string[], dxPx: number, dyPx: number) => void
  /** Escape cancelled a resize whose live preview already reached the model: roll the gesture
   * back (startBox is the pre-gesture model box, for hosts that can only commit) */
  onTransformCancel?: (
    sourceId: string,
    startBox: { x: number; y: number; w: number; h: number; rotationDeg: number },
    groupId?: string,
  ) => void
  /** Multi-selection mouse gesture (drag/resize/rotate) commits every element in one undo step */
  onTransformMulti?: (
    items: Array<{
      sourceId: string
      groupId?: string
      box: { x: number; y: number; w: number; h: number; rotationDeg: number }
    }>,
  ) => void
  /** Group being edited from inside after double-click-into-group (its children are selectable/editable) */
  enteredGroupId?: string | null
  /** Enter in-group editing of a top-level group (childId is the member to select, at any depth; may be empty) */
  onEnterGroup?: (groupId: string, childId: string | null) => void
  /** Connector endpoint drag committed: new endpoints in slide px; start/end = attachment change for that end (undefined keep, null detach, object attach) */
  onEditConnectorEndpoints?: (
    sourceId: string,
    ep: {
      x1: number
      y1: number
      x2: number
      y2: number
      start?: { targetId: string; idx: number } | null
      end?: { targetId: string; idx: number } | null
    },
  ) => void
  /** Shape draw mode (ribbon gallery pick): crosshair cursor, mousedown draws over anything; click = default size */
  drawMode?: { kind: string } | null
  /** Draw gesture committed: box to insert (slide px; flipH/flipV restore a line's drag direction) */
  onDrawCommit?: (rect: DrawRect) => void
  /** Draw mode cancelled from inside the canvas (Escape) */
  onDrawCancel?: () => void
  /** Yellow adjust-handle drag: full avLst map; preview=true during the drag, false on release */
  onAdjust?: (sourceId: string, adjust: Record<string, number>, preview: boolean) => void
  /** Edit Points mode: the shape shows draggable vertices instead of the transform frame */
  editPoints?: EditPointsState | null
  onEditPoints?: (
    sourceId: string,
    path: { w: number; h: number; cmds: PathCmd[] },
    preview: boolean,
  ) => void
  onEditPointsVertex?: (vertex: number | null) => void
  onEditPointsDragging?: (dragging: boolean) => void
  /** The motion path of the effect picked on the Animations tab, drawn from its object; `editing` shows its points */
  motionPath?: { sourceId: string; path: string; editing: boolean } | null
  onMotionPath?: (path: string) => void
  /** Edit Points on a motion path: a right-click on one of its points or on its line */
  onMotionPathMenu?: (rows: PathPointMenuRow[], x: number, y: number) => void
  /** Path Animation > Custom: the path being drawn for these objects; null from onPathDraw gives it up */
  pathDraw?: {
    sourceIds: string[]
    rows: number[] | null
    kind: PathDrawKind
    fromCentre: boolean
  } | null
  /**
   * The drawn path for each of those objects, as PowerPoint for Mac keeps it: for selected
   * objects it starts at the object's centre when `fromCentre`; otherwise, and for effects
   * selected in the pane, it stays where it was drawn.
   */
  onPathDraw?: (paths: Record<string, string> | null) => void
  /** Grid and Guides: what a drag or a resize snaps to */
  snap?: SnapOptions
}

export interface SnapOptions {
  /** Smart Guides: snap to the other objects and the slide's edges and centre */
  smart: boolean
  /** Snap to Grid: the grid spacing in slide px, or null when off */
  gridStep: number | null
  /** the drawing guides on show, in slide px */
  guideV: number[]
  guideH: number[]
}

/** the nearest grid line, when Snap to Grid is on */
export const snapToGridLine = (value: number, step: number | null | undefined): number =>
  step && step > 0 ? Math.round(value / step) * step : value

/**
 * Canvas bleed margin (slide px): PowerPoint's edit view draws elements that extend past the
 * slide boundary on the surrounding workspace, but pixels outside the canvas cannot be drawn.
 * Add a bleed ring around the Stage; content is wrapped in an offset Group (slide coordinate
 * system unchanged), and the Stage container is absolutely positioned at -BLEED to align.
 */
export const CANVAS_BLEED = 160

/* Screenshot-automation hook (fidelity-compare): window.__genofficeHidePhPrompts = true +
 * dispatching 'genoffice:hide-ph-prompts' hides empty-placeholder hints on the edit canvas. */
const hidePhPromptsListeners = new Set<() => void>()
window.addEventListener('genoffice:hide-ph-prompts', () => {
  for (const l of hidePhPromptsListeners) l()
})
const subscribeHidePhPrompts = (cb: () => void) => {
  hidePhPromptsListeners.add(cb)
  return () => {
    hidePhPromptsListeners.delete(cb)
  }
}
const getHidePhPrompts = () =>
  !!(window as { __genofficeHidePhPrompts?: boolean }).__genofficeHidePhPrompts

/** Default rotate-handle snapping: lock onto 45° multiples (Shift switches to 15° steps) */
const ROTATION_SNAPS = [0, 45, 90, 135, 180, 225, 270, 315]
const ROTATION_SNAP_TOLERANCE = 5

/** Walk up the Konva parent chain to the owning node_<sourceId> Group (null for background/decoration/stage). */
function nodeIdFromTarget(t: Konva.Node | null): string | null {
  while (t && t !== t.getStage()) {
    const id = typeof t.id === 'function' ? t.id() : ''
    if (id && id.startsWith('node_')) return id.slice('node_'.length)
    t = t.getParent()
  }
  return null
}

/**
 * Node count from which a slide counts as "dense" and gets its raster pressure capped:
 * every edit redraws the whole layer, and on a ~600-element page at pixelRatio 3 that keeps the
 * GPU command buffer near-full — the prime suspect for the sporadic renderer main-thread freeze.
 */
export const DENSE_SLIDE_NODE_COUNT = 300

/** Total node count including group children (a dense page may hide its elements inside groups). */
function countNodes(nodes: RenderNode[]): number {
  let n = 0
  for (const node of nodes) {
    n += 1
    if (node.type === 'group') n += countNodes((node as GroupRenderNode).children)
  }
  return n
}

/** Below this node count a slide is "light": full-layer redraws are cheap enough to afford
 * full-resolution rasterization at deep zoom (retina × 300% needs ratio 6; at that point the
 * whole bitmap — content and selection chrome — would otherwise be a 2× upscale and read soft). */
export const LIGHT_SLIDE_NODE_COUNT = 100

/**
 * Main-canvas rasterization ratio. Zoom is a pure CSS transform on the Stage's container, so
 * without this the bitmap stays at devicePixelRatio and zoom>1 just stretches it (blurry).
 * Never below devicePixelRatio (zoom<1 keeps the old quality); capped to bound canvas memory —
 * the cap is tiered by node count because full-layer redraw cost scales with ratio² × node
 * count: light pages get the full dpr×zoom (up to 6, ~160 MB transient on a slide-sized stage),
 * mid pages keep the historical 3, and dense slides skip the zoom upscale and cap harder.
 */
export function canvasPixelRatio(devicePixelRatio: number, zoom: number, nodeCount = 0): number {
  if (nodeCount >= DENSE_SLIDE_NODE_COUNT) return Math.min(devicePixelRatio || 1, 2)
  const cap = nodeCount < LIGHT_SLIDE_NODE_COUNT ? 6 : 3
  return Math.min((devicePixelRatio || 1) * Math.max(zoom, 1), cap)
}

/** Selection-chrome stroke width (canvas px): as thin as possible while staying SOLID.
 * Chrome geometry sits at arbitrary fractional coordinates, so a stroke near 1 raster px
 * anti-aliases into two ~50%-alpha pixels — faint gray, not a line. ~1.7 raster px keeps a
 * fully-covered core at any alignment; the screen floor (~1.5 device px) keeps it solid
 * when zooming out shrinks canvas px below device px. */
function chromeHairline(zoom: number, nodeCount = 0): number {
  const dpr = window.devicePixelRatio || 1
  const z = Math.max(zoom, 0.1)
  return Math.max(1.5 / (dpr * z), 1.7 / canvasPixelRatio(dpr, zoom, nodeCount))
}

/** Counter-scale the Transformer chrome for a given zoom so the frame, anchors and
 * rotate handle hold a constant on-screen size. Called from JSX values on commits and
 * imperatively per frame during a live zoom gesture — the Transformer sits on its own
 * layer, so the per-frame redraw touches only the chrome, never the slide raster. */
function applyChromeZoom(tr: Konva.Transformer, zoom: number, nodeCount: number): void {
  const z = Math.max(zoom, 0.1)
  const cs = Math.min(1, Math.sqrt(z))
  const hl = chromeHairline(zoom, nodeCount)
  tr.setAttrs({
    borderStrokeWidth: hl,
    anchorStrokeWidth: hl,
    anchorSize: (8 * cs) / z,
    rotateAnchorOffset: (50 * cs) / z,
    anchorStyleFunc: (a: Konva.Rect) => styleRotaterAnchor(a, (ROTATER_SIZE * cs) / z),
  })
  tr.forceUpdate()
  tr.getLayer()?.batchDraw()
}

/** PowerPoint's adjust-handle yellow — canvas editing chrome, identical in both
 * themes (like the Transformer's white anchors). */
const ADJUST_HANDLE_FILL = '#ffc94d'
const ADJUST_HANDLE_STROKE = '#a97d00'
/** PowerPoint's Edit Points chrome: black vertex squares, white control squares (both themes). */
const EDIT_POINT_FILL = '#000000'
const EDIT_POINT_CONTROL_FILL = '#ffffff'
const EDIT_POINT_SIZE = 7

/** Box-local px ↔ stage (slide px) for a possibly rotated/flipped element frame. */
function boxMappers(b: ShapeRenderNode['box']) {
  const rot = ((b.rotationDeg || 0) * Math.PI) / 180
  const cos = Math.cos(rot)
  const sin = Math.sin(rot)
  const toStage = (px: number, py: number) => {
    const lx = b.flipH ? b.w - px : px
    const ly = b.flipV ? b.h - py : py
    const dx = lx - b.w / 2
    const dy = ly - b.h / 2
    return { x: b.x + b.w / 2 + dx * cos - dy * sin, y: b.y + b.h / 2 + dx * sin + dy * cos }
  }
  const toLocal = (sx: number, sy: number) => {
    const dx = sx - (b.x + b.w / 2)
    const dy = sy - (b.y + b.h / 2)
    let lx = b.w / 2 + dx * cos + dy * sin
    let ly = b.h / 2 - dx * sin + dy * cos
    if (b.flipH) lx = b.w - lx
    if (b.flipV) ly = b.h - ly
    return { x: lx, y: ly }
  }
  return { toStage, toLocal }
}

/**
 * Edit Points handles: black squares on the path vertices, white squares on the
 * selected vertex's Bezier controls. Dragging edits a copy of the path taken at
 * drag start and commits it as previews (the rebuilt slide re-renders the
 * geometry live) with a final commit on release; the drag-start copy keeps the
 * handles honest while throttled previews are still in flight. Double-clicking
 * the outline adds a vertex there.
 */
function EditPointsHandles({
  node,
  zoom,
  chromeScale,
  chrome,
  selected,
  onSelectVertex,
  onChange,
  onDragging,
}: {
  node: ShapeRenderNode
  zoom: number
  chromeScale: number
  chrome: string
  selected: number | null
  onSelectVertex: (vertex: number | null) => void
  onChange: (path: { w: number; h: number; cmds: PathCmd[] }, preview: boolean) => void
  onDragging: (dragging: boolean) => void
}) {
  const b = node.box
  const base = useMemo(() => shapeToEditablePath(node), [node])
  const [live, setLive] = useState<PathCmd[] | null>(null)
  const dragRef = useRef<{ cmds: PathCmd[]; sx: number; sy: number } | null>(null)
  useEffect(() => {
    if (!dragRef.current) setLive(null)
  }, [node])
  const cmds = live ?? base
  if (!cmds) return null
  const { toStage, toLocal } = boxMappers(b)
  const z = Math.max(zoom, 0.1)
  const size = (EDIT_POINT_SIZE * chromeScale) / z
  const verts = vertices(cmds)
  const sel = selected != null ? verts[selected] : undefined
  const commit = (next: PathCmd[], preview: boolean) => {
    setLive(next)
    onChange({ w: b.w, h: b.h, cmds: next }, preview)
  }
  /** Stage-space drag delta → box-local delta (rotation/flip are linear, so map the two ends) */
  const localDelta = (t: Konva.Node) => {
    const d = dragRef.current!
    const a = toLocal(d.sx, d.sy)
    const c = toLocal(t.x(), t.y())
    return { dx: c.x - a.x, dy: c.y - a.y }
  }
  const startDrag = (t: Konva.Node) => {
    dragRef.current = { cmds, sx: t.x(), sy: t.y() }
    onDragging(true)
  }
  const dragHandlers = (apply: (cmds: PathCmd[], dx: number, dy: number) => PathCmd[]) => ({
    draggable: true,
    onDragStart: (e: Konva.KonvaEventObject<DragEvent>) => startDrag(e.target),
    onDragMove: (e: Konva.KonvaEventObject<DragEvent>) => {
      const d = dragRef.current
      if (!d) return
      const { dx, dy } = localDelta(e.target)
      commit(apply(d.cmds, dx, dy), true)
    },
    onDragEnd: (e: Konva.KonvaEventObject<DragEvent>) => {
      const d = dragRef.current
      if (!d) return
      const { dx, dy } = localDelta(e.target)
      dragRef.current = null
      commit(apply(d.cmds, dx, dy), false)
      onDragging(false)
    },
  })
  const square = (p: { x: number; y: number }, fill: string) => ({
    x: p.x,
    y: p.y,
    width: size,
    height: size,
    offsetX: size / 2,
    offsetY: size / 2,
    fill,
    stroke: fill === EDIT_POINT_FILL ? EDIT_POINT_CONTROL_FILL : EDIT_POINT_FILL,
    strokeWidth: 1 / z,
  })
  const outline = toSvgPath(
    cmds.map((c) => {
      const pts: number[] = []
      for (let i = 0; i < c.pts.length; i += 2) {
        const p = toStage(c.pts[i]!, c.pts[i + 1]!)
        pts.push(p.x, p.y)
      }
      return { op: c.op, pts }
    }),
  )
  return (
    <>
      <Path
        data={outline}
        stroke={chrome}
        strokeWidth={1 / z}
        opacity={0}
        hitStrokeWidth={(10 * chromeScale) / z}
        onDblClick={(e) => {
          const p = e.target.getRelativePointerPosition()
          if (!p) return
          const l = toLocal(p.x, p.y)
          const hit = nearestOnPath(cmds, l.x, l.y)
          if (!hit || hit.dist > (10 * chromeScale) / z) return
          const next = insertVertex(cmds, hit.cmd, hit.t)
          commit(next, false)
          onSelectVertex(vertices(next).findIndex((v) => v.cmd === hit.cmd))
        }}
      />
      {sel &&
        (['in', 'out'] as const).map((which) => {
          const h = which === 'in' ? sel.cIn : sel.cOut
          if (!h) return null
          const from = toStage(sel.x, sel.y)
          const to = toStage(h.x, h.y)
          return (
            <React.Fragment key={which}>
              <Line points={[from.x, from.y, to.x, to.y]} stroke={chrome} strokeWidth={1 / z} />
              <Rect
                {...square(to, EDIT_POINT_CONTROL_FILL)}
                {...dragHandlers((c, dx, dy) =>
                  moveControl(c, vertices(c)[selected!]!, which, dx, dy),
                )}
              />
            </React.Fragment>
          )
        })}
      {verts.map((v, i) => {
        const p = toStage(v.x, v.y)
        return (
          <Rect
            key={i}
            {...square(p, EDIT_POINT_FILL)}
            {...(i === selected ? { stroke: chrome, strokeWidth: 2 / z } : {})}
            onMouseDown={() => onSelectVertex(i)}
            {...dragHandlers((c, dx, dy) => moveVertex(c, vertices(c)[i]!, dx, dy))}
          />
        )
      })}
    </>
  )
}

/**
 * Yellow adjust handles for the single selected adjustable shape (preset avLst
 * edit). The handle position derives from the committed node; during a drag it
 * is pinned imperatively to the constraint path, and onAdjust fires throttled
 * preview commits (the rebuilt slide re-renders the geometry live) with a final
 * non-preview commit on release — one whole drag = one undo step.
 */
function AdjustHandles({
  node,
  zoom,
  chromeScale,
  onAdjust,
}: {
  node: ShapeRenderNode
  zoom: number
  chromeScale: number
  onAdjust: (adjust: Record<string, number>, preview: boolean) => void
}) {
  const specs = adjustHandleSpecs(node)
  if (!specs.length) return null
  const b = node.box
  const val = (k: string, d: number) => node.adjust?.[k] ?? d
  /** Committed values for every handle key (the engine rewrites the whole avLst) */
  const fullAdjust = (): Record<string, number> => {
    const out: Record<string, number> = { ...(node.adjust ?? {}) }
    for (const sp of specs) for (const k of sp.keys) if (out[k.name] == null) out[k.name] = k.def
    return out
  }
  const { toStage, toLocal } = boxMappers(b)
  const z = Math.max(zoom, 0.1)
  return (
    <>
      {specs.map((spec) => {
        const p = spec.pos(b.w, b.h, val)
        const s = toStage(p.x, p.y)
        const valuesAt = (t: Konva.Node) => {
          const l = toLocal(t.x(), t.y())
          return spec.values(b.w, b.h, l.x, l.y, val)
        }
        return (
          <Circle
            key={spec.keys.map((k) => k.name).join('-')}
            x={s.x}
            y={s.y}
            radius={(5 * chromeScale) / z}
            fill={ADJUST_HANDLE_FILL}
            stroke={ADJUST_HANDLE_STROKE}
            strokeWidth={1 / z}
            draggable
            onDragMove={(e) => {
              const merged = { ...fullAdjust(), ...valuesAt(e.target) }
              // pin the handle onto its constraint path
              const np = spec.pos(b.w, b.h, (k, d) => merged[k] ?? d)
              const ns = toStage(np.x, np.y)
              e.target.position(ns)
              onAdjust(merged, true)
            }}
            onDragEnd={(e) => {
              onAdjust({ ...fullAdjust(), ...valuesAt(e.target) }, false)
            }}
          />
        )
      })}
    </>
  )
}

export function SlideCanvas({
  slide,
  selectedIds,
  onSelect,
  onEditText,
  onTransform,
  onEditTableCell,
  tableRange,
  onTableRange,
  chartPick,
  onChartPick,
  smartArtPick,
  onSmartArtPick,
  onSmartArtPicture,
  tableGridlines,
  onTableColResize,
  onTableRowResize,
  onPlayMedia,
  onOpenObject,
  onEditSmartArt,
  onOpenContextTab,
  onContextMenu,
  images,
  editingText,
  zoom = 1,
  onMarqueeSelect,
  onDuplicateTo,
  onTransformMulti,
  onTransformCancel,
  enteredGroupId,
  onEnterGroup,
  onEditConnectorEndpoints,
  drawMode,
  onDrawCommit,
  onDrawCancel,
  onAdjust,
  editPoints,
  onEditPoints,
  onEditPointsVertex,
  onEditPointsDragging,
  motionPath,
  onMotionPath,
  onMotionPathMenu,
  pathDraw,
  onPathDraw,
  snap,
  ref,
}: Props) {
  const trRef = useRef<Konva.Transformer>(null)
  const layerRef = useRef<Konva.Layer>(null)
  const stageRef = useRef<Konva.Stage>(null)
  useEffect(() => {
    const stage = stageRef.current
    const el = stage?.container()
    if (!stage || !el) return
    // ahead of Konva's own listeners, which sit on the element inside
    const flush = () => drawPendingLayers(stage.getLayers())
    const events = ['pointerdown', 'mousedown', 'touchstart'] as const
    for (const name of events) el.addEventListener(name, flush, true)
    return () => {
      for (const name of events) el.removeEventListener(name, flush, true)
    }
  }, [])

  useImperativeHandle(ref, () => ({
    startNodeDrag(sourceId, ev) {
      const stage = stageRef.current
      const n = stage?.findOne<Konva.Node>(`#node_${sourceId}`)
      if (!stage || !n?.draggable()) return
      // Same path as a real press on the node: Konva's own mousedown listener arms the drag and
      // the window mousemove handler starts it once the pointer travels dragDistance
      stage.setPointersPositions(ev)
      n.fire('mousedown', { evt: ev, type: 'mousedown', target: n, currentTarget: n }, false)
    },
  }))

  const nodeCount = useMemo(() => countNodes(slide.nodes), [slide])
  const dense = nodeCount >= DENSE_SLIDE_NODE_COUNT

  // Zoom the raster and the selection chrome react to: during an active zoom (slider drag,
  // repeated wheel commits) both hold their last settled value — the CSS transform scales
  // them visually, which is smooth — and re-fit once the zoom stops changing. Recomputing
  // per commit forced a full-layer re-raster each time (very expensive at high pixel
  // ratios), which made the gesture stutter.
  const [settledZoom, setSettledZoom] = useState(zoom)
  useEffect(() => {
    if (settledZoom === zoom) return
    const t = window.setTimeout(() => setSettledZoom(zoom), 150)
    return () => window.clearTimeout(t)
  }, [zoom, settledZoom])

  // Bundled @font-face fonts (Carlito) and Office-private FontFaces (doc-fonts.ts) may finish
  // loading after the first draw; canvas text drawn with a fallback face must be redrawn once
  // the real font is available. 'loadingdone' covers faces added at any later point.
  useEffect(() => {
    let live = true
    const redraw = () => {
      if (!live) return
      for (const l of stageRef.current?.getLayers() ?? []) l.batchDraw()
    }
    document.fonts?.ready?.then(redraw).catch(() => {})
    document.fonts?.addEventListener?.('loadingdone', redraw)
    return () => {
      live = false
      document.fonts?.removeEventListener?.('loadingdone', redraw)
    }
  }, [])

  // Re-rasterize on settled zoom changes. The slide dep covers layers (re)created between
  // zoom changes; the resolution media query covers devicePixelRatio changes (window dragged
  // to another display) — it matches the current dpr, so it must be re-armed after each change.
  useEffect(() => {
    const apply = () => {
      const ratio = canvasPixelRatio(window.devicePixelRatio, settledZoom, nodeCount)
      for (const l of stageRef.current?.getLayers() ?? []) {
        if (l.getCanvas().getPixelRatio() !== ratio) {
          l.getCanvas().setPixelRatio(ratio)
          l.batchDraw()
        }
      }
    }
    apply()
    let mq: MediaQueryList | null = null
    const onDprChange = () => {
      apply()
      arm()
    }
    const arm = () => {
      mq?.removeEventListener('change', onDprChange)
      mq = window.matchMedia(`(resolution: ${window.devicePixelRatio}dppx)`)
      mq.addEventListener('change', onDprChange)
    }
    arm()
    return () => mq?.removeEventListener('change', onDprChange)
  }, [settledZoom, slide, nodeCount])
  const [guides, setGuides] = useState<Guide[]>([])
  // Equal-spacing double-headed arrows (while dragging); same-size matched elements (while resizing, listed per dimension)
  const [spacing, setSpacing] = useState<SpacingIndicator[]>([])
  const [sizeMatch, setSizeMatch] = useState<{ w: string[]; h: string[] } | null>(null)
  const sizeMatchKeyRef = useRef('')
  // A marquee drag just ended on this gesture: swallow the trailing click so it doesn't select the node under the cursor
  const suppressClickRef = useRef(false)
  // Full-page background-like nodes: a drag on one that is not yet selected rubber-bands
  // instead of moving it; once selected it drags like any other node (PowerPoint)
  const backgroundIds = useMemo(
    () => new Set(slide.nodes.filter((n) => n.background).map((n) => n.sourceId)),
    [slide],
  )
  // Rubber-band selection rectangle (slide coordinates); null = not rubber-band selecting
  const [marquee, setMarquee] = useState<{ x1: number; y1: number; x2: number; y2: number } | null>(
    null,
  )
  const marqueeRef = useRef<{ x1: number; y1: number; x2: number; y2: number } | null>(null)
  const marqueeCleanupRef = useRef<(() => void) | null>(null)
  useEffect(() => () => marqueeCleanupRef.current?.(), [])
  // The gesture is tracked on window, not the Stage: a release outside the canvas (over the
  // thumbnail strip, the ribbon, another monitor) must still end it, or the rectangle keeps
  // following a pointer whose button is already up and hijacks the next click as its release.
  const beginMarquee = (
    stage: Konva.Stage,
    start: { x: number; y: number },
    keep: string[] | null,
  ) => {
    marqueeCleanupRef.current?.()
    marqueeRef.current = { x1: start.x, y1: start.y, x2: start.x, y2: start.y }
    setMarquee(null) // Only show after moving past the threshold
    const onMove = (ev: MouseEvent) => {
      const m = marqueeRef.current
      if (!m) return
      stage.setPointersPositions(ev)
      const raw = stage.getPointerPosition()
      if (!raw) return
      m.x2 = raw.x - CANVAS_BLEED
      m.y2 = raw.y - CANVAS_BLEED
      // Within 3 screen px counts as a click; don't show the selection rectangle
      if (Math.hypot(m.x2 - m.x1, m.y2 - m.y1) * zoom > 3) setMarquee({ ...m })
    }
    const finish = () => {
      marqueeCleanupRef.current?.()
      const m = marqueeRef.current
      marqueeRef.current = null
      if (!m) return
      setMarquee(null)
      if (Math.hypot(m.x2 - m.x1, m.y2 - m.y1) * zoom <= 3) return // A click, not a rubber-band selection
      suppressClickRef.current = true
      const [lx, rx] = m.x1 < m.x2 ? [m.x1, m.x2] : [m.x2, m.x1]
      const [ty, by] = m.y1 < m.y2 ? [m.y1, m.y2] : [m.y2, m.y1]
      const inside = slide.nodes
        .filter((n) => {
          if (n.decoration || n.background) return false
          const b = n.box
          return b.x >= lx && b.x + b.w <= rx && b.y >= ty && b.y + b.h <= by
        })
        .map((n) => n.sourceId)
      const ids = keep ? [...keep, ...inside.filter((id) => !keep.includes(id))] : inside
      if (ids.length) onMarqueeSelect!(ids)
      else if (!keep) onSelect(null) // A marquee that started on a background node skipped the mousedown clear
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', finish)
    marqueeCleanupRef.current = () => {
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', finish)
      marqueeCleanupRef.current = null
    }
  }

  // Handles keep a constant on-screen size at zoom ≥ 1, but shrink gently (√zoom) when zoomed
  // out so they stay proportionate to the shrinking content. Chrome sizing follows the
  // committed zoom directly (the Transformer lives on its own cheap layer), not settledZoom —
  // only the expensive raster ratio waits for the zoom to settle.
  const chromeScale = Math.min(1, Math.sqrt(Math.max(zoom, 0.1)))

  // Rotate hover cursor: 30% larger than the handle's current on-screen size
  const rotateCursor = useMemo(
    () => makeRotateCursor(ROTATER_SIZE * chromeScale * 1.3),
    [chromeScale],
  )

  // Selection chrome flips to white on dark backgrounds so the frame stays visible —
  // judged under the selection itself (a text box on a white plate over a colored page
  // needs dark chrome), falling back to the page verdict when nothing is selected or a
  // selected id lives inside a group (group-local coords).
  const selStroke = useMemo(() => {
    const boxes = selectedIds
      .map((id) => slide.nodes.find((n) => n.sourceId === id)?.box)
      .filter((b): b is NonNullable<typeof b> => !!b)
    let region: { x: number; y: number; w: number; h: number } | null = null
    if (boxes.length === selectedIds.length && boxes.length > 0) {
      const x = Math.min(...boxes.map((b) => b.x))
      const y = Math.min(...boxes.map((b) => b.y))
      region = {
        x,
        y,
        w: Math.max(...boxes.map((b) => b.x + b.w)) - x,
        h: Math.max(...boxes.map((b) => b.y + b.h)) - y,
      }
    }
    return selectionChromeColor(slide, images, region)
  }, [slide, images, selectedIds])

  // Hairline width for the current zoom + raster resolution (canvas px)
  const hairline = useMemo(() => chromeHairline(zoom, nodeCount), [zoom, nodeCount])

  // During a live zoom gesture (pinch/slider) only the CSS transform moves — no React
  // commit — so the chrome would stretch with the content and then snap back at commit.
  // Counter-scale it imperatively every previewed frame instead; at commit the JSX lands
  // on exactly the same values, so the gesture ends with no visible jump.
  useEffect(() => {
    const onPreview = (e: Event) => {
      const z = (e as CustomEvent<number>).detail
      if (typeof z !== 'number' || !trRef.current) return
      applyChromeZoom(trRef.current, z, nodeCount)
    }
    window.addEventListener(ZOOM_PREVIEW_EVENT, onPreview)
    return () => window.removeEventListener(ZOOM_PREVIEW_EVENT, onPreview)
  }, [nodeCount])

  // In-flight shape draw gesture (slide coordinates); preview only shows past the click threshold
  const drawRef = useRef<{ x1: number; y1: number; x2: number; y2: number; shift: boolean } | null>(
    null,
  )
  const [drawPreview, setDrawPreview] = useState<DrawRect | null>(null)

  // Draw mode: Escape cancels; toggling Shift mid-drag re-constrains the preview without mouse movement
  useEffect(() => {
    if (!drawMode) {
      drawRef.current = null
      setDrawPreview(null)
      return
    }
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') {
        drawRef.current = null
        setDrawPreview(null)
        onDrawCancel?.()
        return
      }
      if (ev.key === 'Shift') {
        const d = drawRef.current
        if (!d) return
        d.shift = ev.type === 'keydown'
        setDrawPreview(resolveDrawRect(drawMode.kind, d.x1, d.y1, d.x2, d.y2, d.shift))
      }
    }
    window.addEventListener('keydown', onKey)
    window.addEventListener('keyup', onKey)
    return () => {
      window.removeEventListener('keydown', onKey)
      window.removeEventListener('keyup', onKey)
    }
  }, [drawMode, onDrawCancel])

  // Resize modifiers (PowerPoint): Shift keeps the aspect ratio and snaps rotation to 15° steps;
  // Ctrl on Windows scales about the center (Konva itself honours Alt/Option for that);
  // Cmd on mac (Alt elsewhere) sizes without snapping.
  const [shiftHeld, setShiftHeld] = useState(false)
  const [ctrlHeld, setCtrlHeld] = useState(false)
  const [snapOff, setSnapOff] = useState(false)
  useEffect(() => {
    const setSnaps = (fine: boolean) => {
      const tr = trRef.current
      if (!tr) return
      tr.rotationSnaps(fine ? Array.from({ length: 24 }, (_, i) => i * 15) : ROTATION_SNAPS)
      tr.rotationSnapTolerance(fine ? 7.5 : ROTATION_SNAP_TOLERANCE)
    }
    const onKey = (e: KeyboardEvent) => {
      setSnaps(e.shiftKey)
      setShiftHeld(e.shiftKey)
      setCtrlHeld(e.ctrlKey)
      setSnapOff(isSnapOverrideModifier(e))
    }
    const onBlur = () => {
      setSnaps(false)
      setShiftHeld(false)
      setCtrlHeld(false)
      setSnapOff(false)
    }
    window.addEventListener('keydown', onKey)
    window.addEventListener('keyup', onKey)
    window.addEventListener('blur', onBlur)
    return () => {
      window.removeEventListener('keydown', onKey)
      window.removeEventListener('keyup', onKey)
      window.removeEventListener('blur', onBlur)
    }
  }, [])

  // Escape cancels the drag / resize in flight: every selected node snaps back to its model
  // box and nothing is committed. The flag is shared because Konva ends all proxied drags
  // at once, so per-node flags would miss the siblings whose dragend fires first.
  const gestureCancelRef = useRef(false)
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Escape') return
      const stage = stageRef.current
      const tr = trRef.current
      if (!stage) return
      if (marqueeRef.current) {
        e.preventDefault()
        e.stopPropagation()
        marqueeCleanupRef.current?.()
        marqueeRef.current = null
        setMarquee(null)
        return
      }
      const dragging = stage.find((n: Konva.Node) => n.isDragging())
      const transforming = !!tr && (tr as unknown as { _transforming?: boolean })._transforming
      if (!dragging.length && !transforming) return
      e.preventDefault()
      e.stopPropagation()
      gestureCancelRef.current = true
      if (transforming) tr!.stopTransform()
      dragging[0]?.stopDrag()
      queueMicrotask(() => {
        gestureCancelRef.current = false
      })
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  // Final commits of one pointer gesture arrive synchronously per node (Konva fires every
  // proxied dragend / transformend in the same mouseup); they are collected and flushed in a
  // microtask so a multi-selection move is one undo step, like PowerPoint.
  type GestureItem = Parameters<NonNullable<Props['onTransformMulti']>>[0][number]
  const gestureBatchRef = useRef<{
    items: GestureItem[]
    dup: { ids: string[]; dx: number; dy: number } | null
    scheduled: boolean
  }>({ items: [], dup: null, scheduled: false })
  const scheduleGestureFlush = () => {
    const b = gestureBatchRef.current
    if (b.scheduled) return
    b.scheduled = true
    queueMicrotask(() => {
      const { items, dup } = b
      b.items = []
      b.dup = null
      b.scheduled = false
      if (dup && onDuplicateTo) onDuplicateTo(dup.ids, dup.dx, dup.dy)
      if (items.length > 1 && onTransformMulti) onTransformMulti(items)
      else for (const it of items) onTransform(it.sourceId, it.box, undefined, it.groupId)
    })
  }
  const commitGesture: Props['onTransform'] = (sourceId, box, preview, groupId) => {
    if (preview) {
      onTransform(sourceId, box, preview, groupId)
      return
    }
    gestureBatchRef.current.items.push({ sourceId, box, ...(groupId ? { groupId } : {}) })
    scheduleGestureFlush()
  }
  const requestDuplicate = (sourceId: string, dx: number, dy: number) => {
    const b = gestureBatchRef.current
    if (b.dup) b.dup.ids.push(sourceId)
    else b.dup = { ids: [sourceId], dx, dy }
    scheduleGestureFlush()
  }

  // Selection changed -> attach the Transformer to all selected nodes (except connectors: selectable but no transform handles)
  useEffect(() => {
    const tr = trRef.current
    const layer = layerRef.current
    if (!tr || !layer) return
    const nodes = selectedIds
      .filter((id) => {
        const n = findNodeDeep(slide.nodes, id)
        // A lone connector keeps its endpoint handles instead of a frame; in a multi-selection
        // it must be attached, or the Transformer's proxy drag leaves it behind
        return n && (selectedIds.length > 1 || !isConnectorNode(n)) && id !== editPoints?.sourceId
      })
      .map((id) => layer.findOne(`#node_${id}`))
      .filter((n): n is Konva.Node => !!n)
    tr.nodes(nodes)
    tr.getLayer()?.batchDraw()
  }, [selectedIds, slide, enteredGroupId, editPoints?.sourceId])

  // Snap target edges of the other elements (excluding the dragged selection and decoration layer) + page center lines
  const smartGuides = snap?.smart !== false
  const selectionLocked = selectedIds.some((id) => findNodeDeep(slide.nodes, id)?.locked)
  const snapTargets = (excludeIds: string[]): SnapTarget[] => {
    const list: SnapTarget[] = snap ? [{ v: snap.guideV, h: snap.guideH }] : []
    if (!smartGuides) return list
    list.push(
      { v: [slide.widthPx / 2], h: [slide.heightPx / 2] }, // Page center
      { v: [0, slide.widthPx], h: [0, slide.heightPx] }, // Page edges
    )
    for (const n of slide.nodes) {
      if (excludeIds.includes(n.sourceId) || n.decoration || n.background) continue
      const b = n.box
      list.push({ v: [b.x, b.x + b.w / 2, b.x + b.w], h: [b.y, b.y + b.h / 2, b.y + b.h] })
    }
    return list
  }

  // Neighbor boxes for equal-spacing snapping (same exclusion rules as snapTargets)
  const spacingBoxes = (excludeIds: string[]) =>
    slide.nodes
      .filter(
        (n) => smartGuides && !excludeIds.includes(n.sourceId) && !n.decoration && !n.background,
      )
      .map((n) => ({ x: n.box.x, y: n.box.y, w: n.box.w, h: n.box.h }))

  // Bounding box of a multi-select drag (snapped as a whole; if it contains group children the coordinate systems differ, so degrade to no snapping)
  const selBBox = useMemo(() => {
    if (selectedIds.length < 2) return null
    const boxes = selectedIds
      .map((id) => slide.nodes.find((n) => n.sourceId === id))
      .filter((n): n is RenderNode => !!n)
      .map((n) => n.box)
    if (boxes.length !== selectedIds.length) return null
    const x = Math.min(...boxes.map((b) => b.x))
    const y = Math.min(...boxes.map((b) => b.y))
    return {
      x,
      y,
      w: Math.max(...boxes.map((b) => b.x + b.w)) - x,
      h: Math.max(...boxes.map((b) => b.y + b.h)) - y,
    }
  }, [selectedIds, slide])

  const ratioLocked =
    shiftHeld ||
    (selectedIds.length > 0 &&
      selectedIds.every((id) => findNodeDeep(slide.nodes, id)?.type === 'picture'))

  // Resizing snaps the moving edges of the frame to neighbour edges/centers and page lines
  // (PowerPoint smart guides work while sizing too, not just while moving). Unrotated frames
  // only; an edge that same-size snapping already fixed is left alone.
  const resizeGuideKeyRef = useRef('')
  const snapResizeEdges = (
    old: { x: number; y: number; width: number; height: number; rotation: number },
    next: { x: number; y: number; width: number; height: number; rotation: number },
    sized: { w: boolean; h: boolean } | null,
  ) => {
    const out = { ...next }
    const guides: Guide[] = []
    // Transformer boxes are stage-absolute; snap targets live in layer (slide) coordinates
    const off = trRef.current?.getParent()?.getAbsoluteTransform().point({ x: 0, y: 0 }) ?? {
      x: 0,
      y: 0,
    }
    if (next.rotation === 0 && !editPoints) {
      const thr = 3 / Math.max(zoom, 0.1)
      const targets = snapTargets(selectedIds)
      const nearest = (val: number, axis: 'v' | 'h') => {
        let best: number | null = null
        for (const t of targets)
          for (const v of t[axis])
            if (
              Math.abs(v - val) <= thr &&
              (best == null || Math.abs(v - val) < Math.abs(best - val))
            )
              best = v
        return best
      }
      const eps = 1e-6
      const leftMoved = Math.abs(next.x - old.x) > eps
      const rightMoved = Math.abs(next.x + next.width - (old.x + old.width)) > eps
      const topMoved = Math.abs(next.y - old.y) > eps
      const bottomMoved = Math.abs(next.y + next.height - (old.y + old.height)) > eps
      if (!sized?.w && leftMoved !== rightMoved) {
        const edge = (leftMoved ? next.x : next.x + next.width) - off.x
        const guide = nearest(edge, 'v')
        const v = guide ?? (snap?.gridStep ? snapToGridLine(edge, snap.gridStep) : null)
        if (v != null) {
          if (leftMoved) {
            out.width = next.x + next.width - (v + off.x)
            out.x = v + off.x
          } else out.width = v + off.x - next.x
          if (guide != null) guides.push({ axis: 'v', pos: v })
        }
      }
      if (!sized?.h && topMoved !== bottomMoved) {
        const edge = (topMoved ? next.y : next.y + next.height) - off.y
        const guide = nearest(edge, 'h')
        const h = guide ?? (snap?.gridStep ? snapToGridLine(edge, snap.gridStep) : null)
        if (h != null) {
          if (topMoved) {
            out.height = next.y + next.height - (h + off.y)
            out.y = h + off.y
          } else out.height = h + off.y - next.y
          if (guide != null) guides.push({ axis: 'h', pos: h })
        }
      }
    }
    const key = guides.map((g) => `${g.axis}${g.pos}`).join(',')
    if (key !== resizeGuideKeyRef.current) {
      resizeGuideKeyRef.current = key
      setGuides(guides)
    }
    return out
  }

  return (
    <Stage
      ref={stageRef}
      width={slide.widthPx + CANVAS_BLEED * 2}
      height={slide.heightPx + CANVAS_BLEED * 2}
      onMouseDown={(e) => {
        // Draw mode swallows the gesture before any selection logic (drawing works over elements too)
        if (drawMode) {
          if (e.evt.button !== 0) return
          const raw = e.target.getStage()?.getPointerPosition()
          if (!raw) return
          const x = raw.x - CANVAS_BLEED
          const y = raw.y - CANVAS_BLEED
          drawRef.current = { x1: x, y1: y, x2: x, y2: y, shift: e.evt.shiftKey }
          return
        }
        suppressClickRef.current = false
        // Blank = the Stage itself (bleed area), the slide base/background (name=slide-bg),
        // or a full-page background-like node (still click-selectable, but a drag on it
        // rubber-bands instead of moving it)
        const isBlank =
          e.target === e.target.getStage() ||
          (typeof e.target.name === 'function' && e.target.name() === 'slide-bg')
        const hitId = isBlank ? null : nodeIdFromTarget(e.target)
        const onBackground =
          hitId != null && backgroundIds.has(hitId) && !selectedIds.includes(hitId)
        if (!isBlank && !onBackground) return
        // Shift/⌘ (Ctrl) held: the rubber band adds to the current selection (PowerPoint)
        const additive = isToggleModifier(e.evt)
        if (isBlank && !additive) onSelect(null)
        // Mouse-down on blank area -> start rubber-band selection (on release, elements fully inside the rectangle are selected)
        if (e.evt.button !== 0) return
        const raw = e.target.getStage()?.getPointerPosition()
        if (!raw || !onMarqueeSelect) return
        const start = { x: raw.x - CANVAS_BLEED, y: raw.y - CANVAS_BLEED }
        beginMarquee(e.target.getStage()!, start, additive ? selectedIds : null)
      }}
      onMouseMove={(e) => {
        if (drawMode) {
          const d = drawRef.current
          if (!d) return
          const raw = e.target.getStage()?.getPointerPosition()
          if (!raw) return
          d.x2 = raw.x - CANVAS_BLEED
          d.y2 = raw.y - CANVAS_BLEED
          d.shift = e.evt.shiftKey
          // Within 3 screen px still counts as a click; don't show the preview yet
          if (Math.hypot(d.x2 - d.x1, d.y2 - d.y1) * zoom > 3)
            setDrawPreview(resolveDrawRect(drawMode.kind, d.x1, d.y1, d.x2, d.y2, d.shift))
          return
        }
      }}
      onMouseUp={() => {
        if (drawMode) {
          const d = drawRef.current
          drawRef.current = null
          setDrawPreview(null)
          if (!d || !onDrawCommit) return
          // Click (no real drag) = insert at the predefined default size, PowerPoint-style
          const rect =
            Math.hypot(d.x2 - d.x1, d.y2 - d.y1) * zoom <= 3
              ? { x: d.x1, y: d.y1, ...defaultDrawSize(drawMode.kind), click: true }
              : resolveDrawRect(drawMode.kind, d.x1, d.y1, d.x2, d.y2, d.shift)
          onDrawCommit(rect)
          return
        }
      }}
      onContextMenu={(e) => {
        e.evt.preventDefault()
        // Walk up the parent chain to find the node_<sourceId> Group (decoration layer/background has none -> blank-area menu)
        let t: Konva.Node | null = e.target
        let sourceId: string | null = null
        while (t && t !== t.getStage()) {
          const id = typeof t.id === 'function' ? t.id() : ''
          if (id && id.startsWith('node_')) {
            sourceId = id.slice('node_'.length)
            break
          }
          t = t.getParent()
        }
        let cell: { row: number; col: number } | undefined
        if (sourceId) {
          const n = slide.nodes.find((x) => x.sourceId === sourceId)
          const raw = e.target.getStage()?.getPointerPosition()
          // Stage coordinates -> slide coordinates (remove the bleed offset)
          const pos = raw ? { x: raw.x - CANVAS_BLEED, y: raw.y - CANVAS_BLEED } : null
          if (n && n.type === 'table' && pos) {
            const local = tableLocalPointFromStage(pos, n.box)
            // the frame is the table itself, as for a click: its menu, not a cell's
            const onFrame = tableFrameHit(n.box, local, EDGE_GRIP_PX / Math.max(zoom, 0.1))
            const hit = onFrame ? undefined : tableCellAtPoint(n, local)
            if (hit) cell = { row: hit.row, col: hit.col }
          }
        }
        onContextMenu(sourceId, e.evt.clientX, e.evt.clientY, cell)
      }}
      style={{
        position: 'absolute',
        left: -CANVAS_BLEED,
        top: -CANVAS_BLEED,
        cursor: drawMode ? (drawMode.kind === 'textbox' ? 'text' : 'crosshair') : undefined,
      }}
    >
      {/* Draw mode disables node hit-testing: the crosshair gesture must not select/drag elements underneath */}
      <Layer ref={layerRef} x={CANVAS_BLEED} y={CANVAS_BLEED} listening={!drawMode}>
        {/* Slide base: white background + shadow (used to be the Stage's CSS background; the bleed area must show the gray workspace behind).
            Dense slides drop the decorative blur: a canvas shadow re-rasterizes on every full-layer
            redraw and is pure GPU pressure on exactly the pages where the freeze bites. */}
        <Rect
          name="slide-bg"
          x={0}
          y={0}
          width={slide.widthPx}
          height={slide.heightPx}
          fill="#ffffff"
          {...(dense
            ? { stroke: 'rgba(0,0,0,0.15)', strokeWidth: 1 }
            : { shadowColor: 'rgba(0,0,0,0.15)', shadowBlur: 16, shadowOffsetY: 2 })}
        />
        <Rect
          name="slide-bg"
          x={0}
          y={0}
          width={slide.widthPx}
          height={slide.heightPx}
          {...bgFill(slide, images)}
        />
        {slide.nodes.map((n) => (
          <NodeView
            key={n.id}
            node={n}
            onSelect={onSelect}
            onEditText={onEditText}
            onTransform={commitGesture}
            gestureCancelRef={gestureCancelRef}
            onTransformCancel={onTransformCancel}
            onEditTableCell={onEditTableCell}
            tableRange={tableRange?.sourceId === n.sourceId ? tableRange : null}
            onTableRange={onTableRange}
            chartPick={pickFor(n, chartPick)}
            onChartPick={onChartPick}
            smartArtPick={smartArtPick?.sourceId === n.sourceId ? smartArtPick : null}
            onSmartArtPick={onSmartArtPick}
            onSmartArtPicture={onSmartArtPicture}
            tableGridlines={tableGridlines}
            onPlayMedia={onPlayMedia}
            onOpenObject={onOpenObject}
            onEditSmartArt={onEditSmartArt}
            onOpenContextTab={onOpenContextTab}
            onDragGuides={(g, sp) => {
              setGuides(g)
              setSpacing(sp ?? [])
            }}
            snapTargets={snapTargets}
            images={images}
            editingText={editingText}
            livePreview={selectedIds.length === 1}
            zoom={zoom}
            multiDrag={selectedIds.length > 1 && selectedIds.includes(n.sourceId)}
            onDuplicateTo={onDuplicateTo ? requestDuplicate : undefined}
            entered={n.sourceId === enteredGroupId}
            onEnterGroup={onEnterGroup}
            selectedIds={selectedIds}
            selBBox={selBBox}
            spacingBoxes={spacingBoxes}
            gridStep={snap?.gridStep}
            selectionLocked={selectionLocked}
            suppressClickRef={suppressClickRef}
            selStroke={selStroke}
            selHairline={hairline}
          />
        ))}
        {guides.map((g, i) =>
          g.axis === 'v' ? (
            <Line
              key={`v${i}`}
              points={[g.pos, 0, g.pos, slide.heightPx]}
              stroke="#ff2d55"
              strokeWidth={1}
              dash={[4, 4]}
            />
          ) : (
            <Line
              key={`h${i}`}
              points={[0, g.pos, slide.widthPx, g.pos]}
              stroke="#ff2d55"
              strokeWidth={1}
              dash={[4, 4]}
            />
          ),
        )}
        {/* Equal-spacing double-headed arrows (axis=x horizontal spacing, axis=y vertical) */}
        {spacing.map((s, i) => (
          <Arrow
            key={`sp${i}`}
            points={s.axis === 'x' ? [s.from, s.at, s.to, s.at] : [s.at, s.from, s.at, s.to]}
            stroke="#ff2d55"
            fill="#ff2d55"
            strokeWidth={1 / Math.max(zoom, 0.1)}
            pointerAtBeginning
            pointerAtEnding
            pointerLength={5 / Math.max(zoom, 0.1)}
            pointerWidth={4 / Math.max(zoom, 0.1)}
            listening={false}
          />
        ))}
        {/* Same-size match: matched elements highlighted with a dashed outline */}
        {sizeMatch &&
          [...new Set([...sizeMatch.w, ...sizeMatch.h])].map((id) => {
            const n = slide.nodes.find((x) => x.sourceId === id)
            if (!n) return null
            return (
              <Rect
                key={`sz_${id}`}
                x={n.box.x + n.box.w / 2}
                y={n.box.y + n.box.h / 2}
                offsetX={n.box.w / 2 + 2}
                offsetY={n.box.h / 2 + 2}
                width={n.box.w + 4}
                height={n.box.h + 4}
                rotation={n.box.rotationDeg}
                stroke="#ff2d55"
                strokeWidth={1 / Math.max(zoom, 0.1)}
                dash={[4, 3]}
                listening={false}
              />
            )
          })}
        {/* Shape-draw preview: live ghost of the actual shape being drawn (PowerPoint drag behavior) */}
        {drawMode &&
          drawPreview &&
          (() => {
            const p = drawPreview
            // Line kinds preview with their real endpoints (flips encode leftward/upward drags)
            const sx = p.flipH ? p.x + p.w : p.x
            const sy = p.flipV ? p.y + p.h : p.y
            const ex = p.flipH ? p.x : p.x + p.w
            const ey = p.flipV ? p.y : p.y + p.h
            const lineW = 1.33 // 1pt, same as the inserted stroke
            if (isStraightLineKind(drawMode.kind)) {
              return drawMode.kind === 'line' ? (
                <Line
                  points={[sx, sy, ex, ey]}
                  stroke="#000000"
                  strokeWidth={lineW}
                  listening={false}
                />
              ) : (
                <Arrow
                  points={[sx, sy, ex, ey]}
                  stroke="#000000"
                  fill="#000000"
                  strokeWidth={lineW}
                  pointerAtEnding
                  pointerAtBeginning={drawMode.kind === 'lineArrowDouble'}
                  pointerLength={8}
                  pointerWidth={6}
                  listening={false}
                />
              )
            }
            if (isLineDrawKind(drawMode.kind)) {
              const mx = (sx + ex) / 2
              const d =
                drawMode.kind === 'lineBent'
                  ? `M ${sx} ${sy} L ${mx} ${sy} L ${mx} ${ey} L ${ex} ${ey}`
                  : `M ${sx} ${sy} C ${sx + (ex - sx) * 0.6} ${sy} ${sx + (ex - sx) * 0.4} ${ey} ${ex} ${ey}`
              return <Path data={d} stroke="#000000" strokeWidth={lineW} listening={false} />
            }
            const d = shapePreviewPath(drawMode.kind, Math.max(p.w, 1), Math.max(p.h, 1))
            if (d)
              return (
                <Path
                  x={p.x}
                  y={p.y}
                  data={d}
                  fill="rgba(196,62,28,0.45)"
                  stroke="#C43E1C"
                  strokeWidth={1 / Math.max(zoom, 0.1)}
                  listening={false}
                />
              )
            // Preset not covered by the preview geometry: dashed box fallback
            return (
              <Rect
                x={p.x}
                y={p.y}
                width={p.w}
                height={p.h}
                stroke="#4080ff"
                strokeWidth={1 / Math.max(zoom, 0.1)}
                dash={[4, 4]}
                listening={false}
              />
            )
          })()}
        {(() => {
          if (selectedIds.length !== 1) return null
          const n = slide.nodes.find((x) => x.sourceId === selectedIds[0])
          if (!n || n.type !== 'table' || n.decoration || n.box.rotationDeg) return null
          const tbl = n as TableRenderNode
          // One grip per grid boundary; only boundaries a merged cell spans across are skipped
          const spansX = (b: number) => tbl.cells.some((c) => c.x < b - 0.5 && c.x + c.w > b + 0.5)
          const spansY = (b: number) => tbl.cells.some((c) => c.y < b - 0.5 && c.y + c.h > b + 0.5)
          // rtl tables render mirrored: gridX stays logical, so visual boundary = width − gridX
          const tblGridW = tbl.gridX[tbl.gridX.length - 1] ?? n.box.w
          const visX = (i: number) => (tbl.rtl ? tblGridW - tbl.gridX[i]! : tbl.gridX[i]!)
          return [
            ...tbl.gridX.slice(1).flatMap((_, col) =>
              spansX(visX(col + 1))
                ? []
                : [
                    <Rect
                      key={`colgrip_${col}`}
                      x={n.box.x + visX(col + 1) - 3}
                      y={n.box.y}
                      width={6}
                      height={n.box.h}
                      fill="transparent"
                      draggable
                      dragBoundFunc={(pos) => ({ x: pos.x, y: n.box.y + CANVAS_BLEED })}
                      onMouseEnter={(e) => {
                        const st = e.target.getStage()
                        if (st) st.container().style.cursor = 'col-resize'
                      }}
                      onMouseLeave={(e) => {
                        const st = e.target.getStage()
                        if (st) st.container().style.cursor = 'default'
                      }}
                      onDragEnd={(e) => {
                        // rtl: the grip is the column's visual-left edge; width grows leftward
                        const newW = Math.max(
                          12,
                          tbl.rtl
                            ? n.box.x + visX(col) - (e.target.x() + 3)
                            : e.target.x() + 3 - (n.box.x + tbl.gridX[col]!),
                        )
                        onTableColResize(n.sourceId, col, newW)
                      }}
                    />,
                  ],
            ),
            ...(onTableRowResize
              ? tbl.gridY.slice(1).flatMap((b, row) =>
                  spansY(b)
                    ? []
                    : [
                        <Rect
                          key={`rowgrip_${row}`}
                          x={n.box.x}
                          y={n.box.y + b - 3}
                          width={n.box.w}
                          height={6}
                          fill="transparent"
                          draggable
                          dragBoundFunc={(pos) => ({ x: n.box.x + CANVAS_BLEED, y: pos.y })}
                          onMouseEnter={(e) => {
                            const st = e.target.getStage()
                            if (st) st.container().style.cursor = 'row-resize'
                          }}
                          onMouseLeave={(e) => {
                            const st = e.target.getStage()
                            if (st) st.container().style.cursor = 'default'
                          }}
                          onDragEnd={(e) => {
                            const newH = Math.max(
                              10,
                              e.target.y() + 3 - (n.box.y + tbl.gridY[row]!),
                            )
                            onTableRowResize(n.sourceId, row, newH)
                          }}
                        />,
                      ],
                )
              : []),
          ]
        })()}
        {/* Connector selection highlight: dashed bounding box (no transform handles) */}
        {selectedIds.flatMap((id) => {
          const n = slide.nodes.find((x) => x.sourceId === id)
          if (!n || !isConnectorNode(n)) return []
          const b = n.box
          return [
            <Rect
              key={`cxn_sel_${id}`}
              x={b.x + b.w / 2}
              y={b.y + b.h / 2}
              offsetX={b.w / 2 + 3}
              offsetY={b.h / 2 + 3}
              width={b.w + 6}
              height={b.h + 6}
              rotation={b.rotationDeg}
              stroke={selStroke}
              strokeWidth={hairline}
              dash={[4, 3]}
              fill="transparent"
              listening={false}
            />,
          ]
        })}
        {/* Connector endpoint handles: drag an end to reposition it; near a shape's side midpoint it snaps and attaches (stCxn/endCxn) */}
        {onEditConnectorEndpoints &&
          selectedIds.length === 1 &&
          (() => {
            const n = slide.nodes.find((x) => x.sourceId === selectedIds[0])
            if (!n || !isConnectorNode(n) || n.decoration || n.locked || n.box.rotationDeg)
              return null
            const line = (n as ShapeRenderNode).line
            if (!line || line.points.length < 4) return null
            return (
              <ConnectorEndpointHandles
                node={n as ShapeRenderNode}
                slide={slide}
                zoom={zoom}
                stroke={selStroke}
                hairline={hairline}
                onCommit={onEditConnectorEndpoints}
              />
            )
          })()}
      </Layer>
      {/* Selection chrome on its own layer: counter-scaling it during a zoom gesture then
          only redraws these few nodes — redrawing the content layer per frame is what
          made the gesture stutter. The Transformer tracks nodes across layers fine.
          Mirrors the content layer's draw-mode listening switch so the crosshair
          gesture isn't swallowed by the transformer handles. */}
      <Layer x={CANVAS_BLEED} y={CANVAS_BLEED} listening={!drawMode}>
        <Transformer
          ref={trRef}
          // a locked object keeps its frame and gives up its handles
          rotateEnabled={!selectionLocked}
          resizeEnabled={!selectionLocked}
          // Rotating locks onto the 45° multiples when within a few degrees (PowerPoint-style snap)
          rotationSnaps={ROTATION_SNAPS}
          rotationSnapTolerance={ROTATION_SNAP_TOLERANCE}
          // Pictures default to proportional scaling (corner handles); shapes/text boxes scale freely
          keepRatio={ratioLocked}
          centeredScaling={ctrlHeld && !isMac}
          borderStroke={selStroke}
          anchorStroke={selStroke}
          anchorFill="#ffffff"
          // The canvas is CSS-scaled: divide every chrome size by zoom so the frame keeps a constant on-screen weight
          borderStrokeWidth={hairline}
          anchorStrokeWidth={hairline}
          anchorSize={(8 * chromeScale) / Math.max(zoom, 0.1)}
          rotateAnchorOffset={(50 * chromeScale) / Math.max(zoom, 0.1)}
          anchorStyleFunc={(a) =>
            styleRotaterAnchor(a, (ROTATER_SIZE * chromeScale) / Math.max(zoom, 0.1))
          }
          rotateAnchorCursor={rotateCursor}
          boundBoxFunc={(old, next) => {
            // A locked ratio (Shift, pictures) wins over every snap: a snapped edge would break it
            if (
              ratioLocked ||
              snapOff ||
              next.rotation !== old.rotation ||
              Math.abs(next.width - old.width) + Math.abs(next.height - old.height) < 1e-6
            )
              return next
            if (selectedIds.length !== 1) return snapResizeEdges(old, next, null)
            // Same-size snapping: when resizing a single, unrotated, non-picture element (keepRatio conflicts),
            // snap when width/height is close to another element's and highlight the matched element
            const sel = slide.nodes.find((n) => n.sourceId === selectedIds[0])
            if (!sel || sel.box.rotationDeg || sel.type === 'picture' || isConnectorNode(sel))
              return snapResizeEdges(old, next, null)
            const thr = 6 / Math.max(zoom, 0.1)
            const cands = slide.nodes.filter((n) => !n.decoration && n.sourceId !== sel.sourceId)
            const nearest = (val: number, dim: 'w' | 'h') => {
              let best: number | null = null
              for (const c of cands) {
                const v = c.box[dim]
                if (
                  Math.abs(v - val) <= thr &&
                  (best == null || Math.abs(v - val) < Math.abs(best - val))
                )
                  best = v
              }
              return best
            }
            const out = { ...next }
            const match = { w: [] as string[], h: [] as string[] }
            const w = nearest(next.width, 'w')
            if (w != null) {
              // When dragging a left-side anchor keep the right edge fixed (x compensates with width)
              if (Math.abs(next.x - old.x) > 1e-6) out.x = next.x + next.width - w
              out.width = w
              match.w = cands.filter((c) => Math.abs(c.box.w - w) < 0.5).map((c) => c.sourceId)
            }
            const h = nearest(next.height, 'h')
            if (h != null) {
              if (Math.abs(next.y - old.y) > 1e-6) out.y = next.y + next.height - h
              out.height = h
              match.h = cands.filter((c) => Math.abs(c.box.h - h) < 0.5).map((c) => c.sourceId)
            }
            const key = `${match.w.join(',')}|${match.h.join(',')}`
            if (key !== sizeMatchKeyRef.current) {
              sizeMatchKeyRef.current = key
              setSizeMatch(w != null || h != null ? match : null)
            }
            return snapResizeEdges(old, out, { w: w != null, h: h != null })
          }}
          onTransformEnd={() => {
            sizeMatchKeyRef.current = ''
            setSizeMatch(null)
            resizeGuideKeyRef.current = ''
            setGuides([])
          }}
        />
        {editPoints &&
          onEditPoints &&
          !editingText &&
          (() => {
            const n = slide.nodes.find((x) => x.sourceId === editPoints.sourceId)
            if (!n || (n.type !== 'shape' && n.type !== 'text')) return null
            const id = n.sourceId
            return (
              <EditPointsHandles
                node={n as ShapeRenderNode}
                zoom={zoom}
                chromeScale={chromeScale}
                chrome={selStroke}
                selected={editPoints.vertex}
                onSelectVertex={(v) => onEditPointsVertex?.(v)}
                onChange={(path, preview) => onEditPoints(id, path, preview)}
                onDragging={(dragging) => onEditPointsDragging?.(dragging)}
              />
            )
          })()}
        {motionPath &&
          onMotionPath &&
          !editingText &&
          (() => {
            const at = findOnSlide(slide.nodes, motionPath.sourceId)
            if (!at) return null
            // a member's path starts from where it stands on the slide
            const n = memberOnSlide(at.node, at.groups)
            return (
              <MotionPathHandles
                path={motionPath.path}
                origin={{ x: n.box.x + n.box.w / 2, y: n.box.y + n.box.h / 2 }}
                slideW={slide.widthPx}
                slideH={slide.heightPx}
                zoom={zoom}
                chromeScale={chromeScale}
                editing={motionPath.editing}
                onChange={onMotionPath}
                onMenu={onMotionPathMenu}
              />
            )
          })()}
        {onAdjust &&
          !editPoints &&
          selectedIds.length === 1 &&
          !editingText &&
          (() => {
            // Top-level shapes only: entered-group children live in group-local
            // coordinates, which the handle math doesn't map yet
            const n = slide.nodes.find((x) => x.sourceId === selectedIds[0])
            if (!n || (n.type !== 'shape' && n.type !== 'text') || isConnectorNode(n)) return null
            const id = n.sourceId
            return (
              <AdjustHandles
                node={n as ShapeRenderNode}
                zoom={zoom}
                chromeScale={chromeScale}
                onAdjust={(adjust, preview) => onAdjust(id, adjust, preview)}
              />
            )
          })()}
        {pathDraw &&
          onPathDraw &&
          !editingText &&
          (() => {
            const frames = pathDraw.sourceIds.flatMap((id) => {
              const at = findOnSlide(slide.nodes, id)
              if (!at) return []
              const { box } = memberOnSlide(at.node, at.groups)
              const frame = { w: slide.widthPx, h: slide.heightPx }
              return [{ id, x: box.x + box.w / 2, y: box.y + box.h / 2, ...frame }]
            })
            if (!frames.length) return null
            return (
              <MotionPathDraw
                // another tool starts from nothing
                key={pathDraw.kind}
                kind={pathDraw.kind}
                slideW={slide.widthPx}
                slideH={slide.heightPx}
                zoom={zoom}
                chromeScale={chromeScale}
                onDone={(cmds) => {
                  const [x, y] = cmds[0]!.pts as [number, number]
                  const from = (f: (typeof frames)[number]) =>
                    pathDraw.rows || !pathDraw.fromCentre ? f : { ...f, x, y }
                  onPathDraw(
                    Object.fromEntries(frames.map((f) => [f.id, motionPathFromPx(cmds, from(f))])),
                  )
                }}
                onCancel={() => onPathDraw(null)}
              />
            )
          })()}
        {marquee && (
          <Rect
            x={Math.min(marquee.x1, marquee.x2)}
            y={Math.min(marquee.y1, marquee.y2)}
            width={Math.abs(marquee.x2 - marquee.x1)}
            height={Math.abs(marquee.y2 - marquee.y1)}
            fill="rgba(64,128,255,0.08)"
            stroke="#4080ff"
            strokeWidth={1 / Math.max(zoom, 0.1)}
            dash={[4, 4]}
            listening={false}
          />
        )}
      </Layer>
    </Stage>
  )
}

export { computeSnap }

// ── Connector endpoint handles ─────────────────────────────

interface AnchorPt {
  targetId: string
  idx: number
  x: number
  y: number
}

/**
 * Attachable connection points of the other elements: side midpoints of each box
 * (idx matches the engine's rectangle approximation — 0 top, 1 left, 2 bottom, 3 right).
 * Uses the unrotated model box, same as the engine's move-following computation.
 */
function connectorAnchors(slide: RenderSlide, excludeId: string): AnchorPt[] {
  const out: AnchorPt[] = []
  for (const n of slide.nodes) {
    if (n.decoration || n.sourceId === excludeId) continue
    if (n.type === 'placeholder-chip' || isConnectorNode(n)) continue
    const b = n.box
    out.push(
      { targetId: n.sourceId, idx: 0, x: b.x + b.w / 2, y: b.y },
      { targetId: n.sourceId, idx: 1, x: b.x, y: b.y + b.h / 2 },
      { targetId: n.sourceId, idx: 2, x: b.x + b.w / 2, y: b.y + b.h },
      { targetId: n.sourceId, idx: 3, x: b.x + b.w, y: b.y + b.h / 2 },
    )
  }
  return out
}

function ConnectorEndpointHandles({
  node,
  slide,
  zoom,
  stroke,
  hairline,
  onCommit,
}: {
  node: ShapeRenderNode
  slide: RenderSlide
  zoom: number
  /** Selection chrome color (flips to white on dark slide backgrounds) */
  stroke: string
  /** Selection-chrome stroke width (canvas px, zoom- and raster-compensated) */
  hairline: number
  onCommit: NonNullable<Props['onEditConnectorEndpoints']>
}) {
  const [drag, setDrag] = useState<{
    which: 'start' | 'end'
    x: number
    y: number
    snap: AnchorPt | null
  } | null>(null)
  const z = Math.max(zoom, 0.1)
  const pts = node.line!.points
  const start = { x: node.box.x + pts[0]!, y: node.box.y + pts[1]! }
  const end = { x: node.box.x + pts[pts.length - 2]!, y: node.box.y + pts[pts.length - 1]! }
  const anchors = useMemo(() => connectorAnchors(slide, node.sourceId), [slide, node.sourceId])
  const thr = 8 / z
  const nearestAnchor = (x: number, y: number): AnchorPt | null => {
    let best: AnchorPt | null = null
    let bestD = thr
    for (const a of anchors) {
      const d = Math.hypot(a.x - x, a.y - y)
      if (d <= bestD) {
        bestD = d
        best = a
      }
    }
    return best
  }
  const handle = (which: 'start' | 'end', p: { x: number; y: number }) => (
    <Circle
      key={which}
      x={p.x}
      y={p.y}
      radius={4.5 / z}
      fill="#ffffff"
      stroke={stroke}
      strokeWidth={1.5 * hairline}
      hitStrokeWidth={12 / z}
      draggable
      onMouseEnter={(e) => setStageCursor(e, 'crosshair')}
      onMouseLeave={(e) => setStageCursor(e, 'default')}
      onDragMove={(e) => {
        const t = e.target
        const snap = nearestAnchor(t.x(), t.y())
        if (snap) t.position({ x: snap.x, y: snap.y })
        setDrag({ which, x: t.x(), y: t.y(), snap })
      }}
      onDragEnd={(e) => {
        const t = e.target
        const x = t.x()
        const y = t.y()
        const snap = nearestAnchor(x, y)
        // Snap the Konva handle back; the model commit re-renders the connector at its new geometry
        t.position(p)
        setDrag(null)
        const att = snap ? { targetId: snap.targetId, idx: snap.idx } : null
        onCommit(
          node.sourceId,
          which === 'start'
            ? { x1: x, y1: y, x2: end.x, y2: end.y, start: att }
            : { x1: start.x, y1: start.y, x2: x, y2: y, end: att },
        )
      }}
    />
  )
  const fixed = drag?.which === 'start' ? end : start
  return (
    <>
      {/* While dragging: show all attachable anchor dots, highlight the snapped one, and preview the new run as a dashed line */}
      {drag &&
        anchors.map((a) => {
          const active = drag.snap && a.targetId === drag.snap.targetId && a.idx === drag.snap.idx
          return (
            <Circle
              key={`anchor_${a.targetId}_${a.idx}`}
              x={a.x}
              y={a.y}
              radius={(active ? 4 : 2.5) / z}
              fill={active ? CANVAS_COLORS.connectorAnchor.snap : CANVAS_COLORS.connectorAnchor.dot}
              listening={false}
            />
          )
        })}
      {drag && (
        <Line
          points={[fixed.x, fixed.y, drag.x, drag.y]}
          stroke={stroke}
          strokeWidth={hairline}
          dash={[4, 3]}
          listening={false}
        />
      )}
      {handle('start', start)}
      {handle('end', end)}
    </>
  )
}

function bgFill(slide: RenderSlide, images: Map<string, HTMLImageElement>) {
  const f = fillToKonva(slide.background, slide.widthPx, slide.heightPx, images)
  return Object.keys(f).length ? f : { fill: '#ffffff' }
}

interface NodeProps {
  node: RenderNode
  onSelect: (id: string | null, additive?: boolean) => void
  onEditText: (id: string, caret?: EditCaret) => void
  onTransform: Props['onTransform']
  onEditTableCell: Props['onEditTableCell']
  tableRange?: TableRange | null
  onTableRange?: Props['onTableRange']
  chartPick?: ChartSelection | null
  onChartPick?: Props['onChartPick']
  smartArtPick?: SmartArtPick | null
  onSmartArtPick?: Props['onSmartArtPick']
  onSmartArtPicture?: Props['onSmartArtPicture']
  tableGridlines?: boolean
  onPlayMedia?: Props['onPlayMedia']
  onOpenObject?: Props['onOpenObject']
  onEditSmartArt?: Props['onEditSmartArt']
  onOpenContextTab?: Props['onOpenContextTab']
  onDragGuides: (g: Guide[], spacing?: SpacingIndicator[]) => void
  /** Set by the canvas when Escape cancels the gesture in flight: dragend/transformend restore instead of committing */
  gestureCancelRef?: React.MutableRefObject<boolean>
  onTransformCancel?: Props['onTransformCancel']
  snapTargets: (excludeIds: string[]) => SnapTarget[]
  /** Neighbor boxes for equal-spacing snapping (excluding the dragged selection) */
  spacingBoxes?: (excludeIds: string[]) => Array<{ x: number; y: number; w: number; h: number }>
  /** Bounding box of a multi-select drag (snapped as a whole) */
  selBBox?: { x: number; y: number; w: number; h: number } | null
  images: Map<string, HTMLImageElement>
  editingText?: Props['editingText']
  /** Live resize preview only for single selection (multi-select gestures commit per node; the preview's undo-merge semantics don't hold, so it's off) */
  livePreview: boolean
  zoom: number
  /** This node is part of a multi-select drag: disable per-node snapping (each node snapping separately would break relative positions within the selection) */
  multiDrag?: boolean
  /** Per-node duplicate request; the canvas collects a multi-selection into one call */
  onDuplicateTo?: (sourceId: string, dxPx: number, dyPx: number) => void
  /** This group is in in-group editing mode: children are interactive, whole-group hit area is off */
  entered?: boolean
  onEnterGroup?: Props['onEnterGroup']
  /** In-group editing: this node is a member, at any depth, of this top-level group (geometry commits carry it as groupId; snapping/preview disabled) */
  insideGroupId?: string
  /** Members may be typed in: no group above them is flipped (the overlay follows a turn, not a flip) */
  allowChildTextEdit?: boolean
  /** Used by multiDrag computation for in-group-editing children */
  selectedIds?: string[]
  /** Set when a marquee drag just completed on this gesture: the trailing click must not select the node under the cursor */
  suppressClickRef?: React.MutableRefObject<boolean>
  /** Selection chrome color (flips to white on dark slide backgrounds) */
  selStroke?: string
  /** Selection-chrome stroke width (canvas px, zoom- and raster-compensated) */
  selHairline?: number
  /** Snap to Grid spacing in slide px; absent when off */
  gridStep?: number | null
  /** something in the selection is locked: the selection moves together or not at all */
  selectionLocked?: boolean
}

/** Throttle interval for live resize preview (ms): each preview runs an IPC round-trip + full-page relayout */
const PREVIEW_THROTTLE_MS = 50

function NodeView({
  node,
  onSelect,
  onEditText,
  onTransform,
  onEditTableCell,
  tableRange,
  onTableRange,
  chartPick,
  onChartPick,
  smartArtPick,
  onSmartArtPick,
  onSmartArtPicture,
  tableGridlines,
  onPlayMedia,
  onOpenObject,
  onEditSmartArt,
  onOpenContextTab,
  onDragGuides,
  gestureCancelRef,
  onTransformCancel,
  snapTargets,
  spacingBoxes,
  selBBox,
  images,
  editingText,
  livePreview,
  zoom,
  multiDrag,
  onDuplicateTo,
  entered,
  onEnterGroup,
  insideGroupId,
  allowChildTextEdit,
  selectedIds,
  suppressClickRef,
  selStroke = '#232425',
  selHairline,
  gridStep,
  selectionLocked,
}: NodeProps) {
  const { t } = useI18n()
  const gridlines = useMemo(
    () => (tableGridlines && node.type === 'table' ? tableGridlineSegments(node.cells) : []),
    [tableGridlines, node],
  )
  // screenshot automation (fidelity-compare) hides the hint to match print output; the
  // event-backed store re-renders even when no slide switch follows (single-slide decks)
  const hidePhPrompts = useSyncExternalStore(subscribeHidePhPrompts, getHidePhPrompts)
  /** Mid-gesture drawn box for fold gestures (single unflipped selection): the folded
   * size at gesture rate, so frame/hit/content follow the hand instead of the ≤50ms
   * preview clock. Multi-selection/flip gestures never set it — they behave as before. */
  const [gestureBox, setGestureBox] = useState<{
    x: number
    y: number
    w: number
    h: number
  } | null>(null)
  const { box: modelBox } = node
  /** The box the node renders with. In a fold gesture (single unflipped selection) it is the
   * folded size at gesture rate; otherwise the model box, as before. */
  const box = gestureBox ? { ...modelBox, ...gestureBox } : modelBox
  const groupRef = useRef<Konva.Group>(null)
  /** Most recently rendered model width/height (preview responses update it; during a gesture, scale is always relative to it) */
  const boxRef = useRef({ w: box.w, h: box.h })
  /** Fold-gesture working size: the boxRef size folded forward per event, so
   * `t.width/height` always receives the absolute folded size (not a delta) */
  const wRef = useRef(box.w)
  const hRef = useRef(box.h)
  const transformingRef = useRef(false)
  /** true only when this gesture folds the Transformer's scale into the box per event
   * (single unflipped selection, where the live preview re-lays the content out) */
  const foldingRef = useRef(false)
  const lastPreviewRef = useRef(0)
  const previewSentRef = useRef(false)
  /** Latest fold-gesture geometry deferred by the throttle: sent when the window
   * expires with no newer event, so a pointer resting mid-drag still converges on
   * the frame (the frame renders at gesture rate, content only on previews) */
  const pendingPreviewRef = useRef<{
    x: number
    y: number
    w: number
    h: number
    rotationDeg: number
  } | null>(null)
  const previewTimerRef = useRef<number | null>(null)
  /** Model box at transformstart: live preview rewrites `box` mid-gesture, a cancel needs the original */
  const startBoxRef = useRef(box)
  /** Node position captured on every transform event: boxPivotProps derives Konva x/y from
   * box.w/h, so a live-preview re-render would otherwise teleport the node mid-gesture. */
  const gesturePosRef = useRef<{ x: number; y: number } | null>(null)
  // Duplicate-drag ghost: while the modifier is held mid-drag, the dragged node becomes the semi-transparent
  // "copy" (dashed frame) and a static render of the original stays at the source position.
  const [dupDragging, setDupDragging] = useState(false)
  const dupDraggingRef = useRef(false)
  const setDupDrag = (on: boolean) => {
    if (dupDraggingRef.current === on) return
    dupDraggingRef.current = on
    setDupDragging(on)
  }
  /** Window key listeners active during a drag, so pressing/releasing the duplicate modifier with a still
   * pointer still toggles the ghost (drop semantics keep reading it from the mouse event on release). */
  const dupKeyCleanupRef = useRef<(() => void) | null>(null)
  /** Live drag position: the ghost toggle re-renders mid-drag, and the controlled x/y from
   * boxPivotProps must not teleport the node back to the model position (same idea as gesturePosRef). */
  const dragPosRef = useRef<{ x: number; y: number } | null>(null)
  /** the cell a press started on, while the button is held: moving over other cells extends the pick */
  const cellDragRef = useRef<{ row: number; col: number } | null>(null)
  /** the already-picked cell a press landed on again (its click opens the cell) */
  const pressedCellRef = useRef<{ row: number; col: number } | null>(null)
  /** set while a frame press re-fires mousedown to arm Konva's drag */
  const armingDragRef = useRef(false)
  useLayoutEffect(() => {
    const g = groupRef.current
    if (g && dragPosRef.current && g.isDragging()) g.position(dragPosRef.current)
  })
  // fold-gesture working size follows the rendered box whenever no gesture is live,
  // so transformstart always folds from the current model size (node switch, undo,
  // preview commits — a plain useRef(box.w) would go stale on all of them)
  useLayoutEffect(() => {
    if (!transformingRef.current) {
      wRef.current = box.w
      hRef.current = box.h
    }
  })
  useEffect(() => () => dupKeyCleanupRef.current?.(), [])

  // The Transformer's frame/scale basis defaults to getClientRect() (content bounding box). When text
  // overflows the shape box (autofit off and content too tall), overflowing glyphs inflate the bounding
  // box; after shrinking, the Transformer refresh pops the frame back to content size, which looks like
  // "resize doesn't work". Match PowerPoint: handles always sit on the shape box (model box), text may
  // overflow — override getClientRect so the Transformer measures by the model box (live boxRef value).
  useEffect(() => {
    const g = groupRef.current
    if (!g) return
    g.getClientRect = (config?: { skipTransform?: boolean; relativeTo?: Konva.Node }) => {
      const { w, h } = boxRef.current
      const local = { x: 0, y: 0, width: w, height: h }
      if (config?.skipTransform) return local
      const t = g.getAbsoluteTransform(config?.relativeTo)
      const pts = [
        t.point({ x: 0, y: 0 }),
        t.point({ x: w, y: 0 }),
        t.point({ x: w, y: h }),
        t.point({ x: 0, y: h }),
      ]
      const xs = pts.map((p) => p.x)
      const ys = pts.map((p) => p.y)
      const minX = Math.min(...xs)
      const minY = Math.min(...ys)
      return { x: minX, y: minY, width: Math.max(...xs) - minX, height: Math.max(...ys) - minY }
    }
    // a group drawn open has no node of its own; it gets a new one when it is closed again
  }, [entered])

  // Resize-preview response arrived (children already rendered at the new box): rebase the gesture's
  // temporary scale onto the new box so visual size (box × scale) stays continuous — frame follows the hand, content doesn't stretch or flicker.
  // Position must be restored too: the controlled x/y (box center per boxPivotProps) depend on
  // box.w/h, so the re-render would otherwise re-pin the node to the stale model x/y.
  useLayoutEffect(() => {
    const g = groupRef.current
    const prev = boxRef.current
    if (g && transformingRef.current && (prev.w !== box.w || prev.h !== box.h)) {
      if (foldingRef.current) {
        // fold gesture: the preview's box IS the folded request — adopt it as-is
        // (the scale is already ±1; a rebased scale would shrink the drawn box)
        wRef.current = box.w
        hRef.current = box.h
        if (gesturePosRef.current) g.position(gesturePosRef.current)
      } else {
        g.scaleX(rebaseGestureScale(g.scaleX(), prev.w, box.w))
        g.scaleY(rebaseGestureScale(g.scaleY(), prev.h, box.h))
        if (gesturePosRef.current) g.position(gesturePosRef.current)
      }
    }
    boxRef.current = { w: box.w, h: box.h }
  })

  // master/layout decoration layer: read-only display, not selectable/draggable
  if (node.decoration) return <StaticNode node={node} images={images} />

  // Chips are select-only; tables/charts support p:xfrm patch persistence, so they can be dragged/resized.
  // An unselected full-page background rubber-bands on drag (Stage-level marquee); selecting it first
  // makes it movable, so a full-bleed picture can still be repositioned like in PowerPoint.
  const selected = !!selectedIds?.includes(node.sourceId)
  // A table on its own is worked cell by cell (PowerPoint): a press inside picks cells and a
  // drag there extends the pick; the band along its outer edge selects and moves the table.
  // Among other selected objects it moves with them like any node.
  const tableNode = node.type === 'table' ? node : null
  const cellMode = !!tableNode && !!onTableRange && !(selected && (selectedIds?.length ?? 0) > 1)
  const draggable =
    node.type !== 'placeholder-chip' &&
    (!node.background || selected) &&
    !cellMode &&
    !node.locked &&
    !(selected && selectionLocked)
  const tablePoint = (e: Konva.KonvaEventObject<MouseEvent>) => {
    const pos = e.target.getStage()?.getPointerPosition()
    return pos ? tableLocalPointFromStage(pos, box, CANVAS_BLEED) : null
  }
  const onTableFrame = (e: Konva.KonvaEventObject<MouseEvent>): boolean => {
    const local = tablePoint(e)
    return !!local && tableFrameHit(box, local, EDGE_GRIP_PX / Math.max(zoom, 0.1))
  }
  // with cells picked, Shift extends the pick instead of toggling the table in the selection
  const togglesSelection = (evt: MouseEvent) =>
    isToggleModifier(evt) && !(evt.shiftKey && !!tableRange)
  const pickCell = (e: Konva.KonvaEventObject<MouseEvent>, extend: boolean) => {
    if (node.type !== 'table' || !onTableRange) return null
    const local = tablePoint(e)
    const hit = local ? tableCellAtPoint(node, local) : null
    if (!hit) return null
    const ref = { row: hit.row, col: hit.col }
    const anchor = extend && tableRange ? tableRange.anchor : ref
    if (
      !tableRange ||
      tableRange.focus.row !== ref.row ||
      tableRange.focus.col !== ref.col ||
      tableRange.anchor !== anchor
    )
      onTableRange({ sourceId: node.sourceId, anchor, focus: ref })
    return anchor
  }
  // Rotation/flip pivot on the box center (boxPivotProps): the Konva position IS the box
  // center, so model x/y = position − half size — including mid-gesture, since the offset
  // point stays the drawn box's center under any scale.

  const common = {
    id: `node_${node.sourceId}`,
    ...boxPivotProps(box),
    draggable,
    // A slight hand slip on click-select (3~5px is common on trackpads) shouldn't trigger a drag: Konva's
    // default 3px threshold is too sensitive, and once it becomes a drag, onDragMove snapping amplifies it into a visible 6px+ jump that commits to the model.
    // The threshold's semantics are "6 screen px": Konva compares in canvas coordinates, so divide by the canvas CSS zoom.
    dragDistance: 6 / Math.max(zoom, 0.1),
    // Over the text of an editable shape the pointer is an I-beam (a click there places the caret);
    // anywhere else on a movable node it is the move cursor, like PowerPoint/WPS
    onMouseMove: (e: Konva.KonvaEventObject<MouseEvent>) => {
      if (cellDragRef.current && e.evt.buttons === 1) pickCell(e, true)
      else cellDragRef.current = null
      if (cellMode) setStageCursor(e, onTableFrame(e) ? 'move' : 'text')
      else setStageCursor(e, !draggable ? '' : editable && clickOnText() ? 'text' : 'move')
    },
    onMouseDown: (e: Konva.KonvaEventObject<MouseEvent>) => {
      if (e.evt.button !== 0 || !cellMode || !tableNode || armingDragRef.current) return
      if (togglesSelection(e.evt)) return
      const g = groupRef.current
      // the button may come up outside the table, where no node handler sees it
      const release = () => {
        cellDragRef.current = null
        g?.draggable(false)
        window.removeEventListener('mouseup', release)
      }
      window.addEventListener('mouseup', release)
      if (onTableFrame(e)) {
        // the frame: no cells picked, and the press can turn into a move — arm Konva's drag
        // on the node for this press only (same re-fired mousedown as startNodeDrag)
        pressedCellRef.current = null
        if (tableRange) onTableRange?.(null)
        if (!selected) onSelect(node.sourceId)
        if (g) {
          g.draggable(true)
          armingDragRef.current = true
          g.fire('mousedown', { evt: e.evt, type: 'mousedown', target: g, currentTarget: g }, false)
          armingDragRef.current = false
        }
        return
      }
      const single =
        tableRange && !e.evt.shiftKey && cellsInRange(tableNode.cells, tableRange).length === 1
          ? tableRange.anchor
          : null
      if (!selected) onSelect(node.sourceId)
      const anchor = pickCell(e, e.evt.shiftKey)
      cellDragRef.current = anchor
      // a press on the one cell already picked: the click that follows opens it
      pressedCellRef.current =
        anchor && single && cellAt(tableNode.cells, single) === cellAt(tableNode.cells, anchor)
          ? anchor
          : null
    },
    onMouseLeave: (e: Konva.KonvaEventObject<MouseEvent>) => setStageCursor(e, ''),
    onClick: (e: Konva.KonvaEventObject<MouseEvent>) => {
      if (suppressClickRef?.current) {
        suppressClickRef.current = false
        return
      }
      // Konva fires click for every button, and on Windows the DOM contextmenu event
      // arrives only after mouseup — selecting here on a right click would collapse a
      // multi-selection before the menu reads it (menu built without Group, second
      // frame visibly dropped). Right-click selection is owned by onContextMenu, whose
      // guard keeps an existing multi-selection.
      if (e.evt.button !== 0) return
      const additive = isToggleModifier(e.evt)
      // a table's cells and frame are handled on mousedown, where a drag can extend the pick
      // or move the table; the click only opens the cell that was already the one picked
      if (cellMode && tableNode && !togglesSelection(e.evt)) {
        const again = pressedCellRef.current
        pressedCellRef.current = null
        if (again && tableRange && cellsInRange(tableNode.cells, tableRange).length === 1)
          onEditTableCell(node.sourceId, again.row, again.col)
        return
      }
      // a pick only selects: the first edit of a chart from another file still asks before it rebuilds it
      if (node.type === 'chart' && onChartPick && !additive) {
        // the first click selects the chart; from then on a click on a data mark picks inside it
        const pos = e.target.getStage()?.getPointerPosition()
        // a chart in a group is under its groups' frames, turns and flips: its own px come
        // from the canvas transform
        const local = !pos
          ? null
          : insideGroupId
            ? (groupRef.current?.getAbsoluteTransform().copy().invert().point(pos) ?? null)
            : tableLocalPointFromStage(pos, box, CANVAS_BLEED)
        const alone = selected && selectedIds?.length === 1
        const hit = alone && local ? chartPickAt(node, local.x, local.y) : null
        const next = nextChartSelection(chartPick ?? null, node.sourceId, hit)
        if (next || chartPick) onChartPick(next)
      }
      const diagram = diagramOf(node)
      if (diagram && onSmartArtPick && !additive) {
        // the first click selects the diagram; from then on a click on an item's shape picks it
        const alone = selected && selectedIds?.length === 1
        const path = alone ? smartArtPathAt(e) : null
        const next = path ? { sourceId: node.sourceId, path } : null
        if (next || smartArtPick) onSmartArtPick(next)
        // the icon of an empty picture place asks for a picture, as PowerPoint's does
        const slot = alone ? smartArtSlotAt(e) : null
        if (slot) onSmartArtPicture?.(node.sourceId, slot.path)
      }
      // a click on a member of the group that is the selection picks that member (PowerPoint)
      if (isEnterable(node) && onEnterGroup && !additive && selected && selectedIds?.length === 1) {
        const member = memberUnderPointer(e)
        if (member) {
          onEnterGroup(insideGroupId ?? node.sourceId, member)
          return
        }
      }
      onSelect(node.sourceId, additive)
      // Single left click on the text itself starts editing with the caret at the click
      // (PowerPoint/WPS); the frame around the text only selects, so it stays the drag grip.
      if (!additive && editable && clickOnText())
        onEditText(node.sourceId, { x: e.evt.clientX, y: e.evt.clientY })
    },
    onTap: () => onSelect(node.sourceId),
    onDragStart: (e: Konva.KonvaEventObject<DragEvent>) => {
      dragPosRef.current = null
      // Konva stops routing mousemove to shapes while dragging: pin the move cursor here
      setStageCursor(e, 'move')
      if (!onDuplicateTo) return
      const onKey = (ev: KeyboardEvent) => setDupDrag(isDuplicateDragModifier(ev))
      window.addEventListener('keydown', onKey)
      window.addEventListener('keyup', onKey)
      dupKeyCleanupRef.current = () => {
        window.removeEventListener('keydown', onKey)
        window.removeEventListener('keyup', onKey)
        dupKeyCleanupRef.current = null
      }
    },
    onDragMove: (e: Konva.KonvaEventObject<DragEvent>) => {
      // Duplicate modifier held mid-drag shows the ghost (it can be pressed/released at any time during the drag)
      setDupDrag(!!(e.evt && isDuplicateDragModifier(e.evt) && onDuplicateTo))
      const t = e.target
      const free = { x: t.x() - box.w / 2, y: t.y() - box.h / 2 }
      // Shift = axis lock. Every selected node measures its own delta from its own model box, so a
      // multi-selection locks to the same axis without coordination.
      const lock = e.evt?.shiftKey ? constrainAxis(free.x - box.x, free.y - box.y) : null
      const raw = lock ? { x: box.x + lock.dx, y: box.y + lock.dy } : free
      if (lock) t.position({ x: raw.x + box.w / 2, y: raw.y + box.h / 2 })
      dragPosRef.current = { x: t.x(), y: t.y() }
      // Children in in-group editing use a different coordinate system from page snap targets; don't snap.
      // Cmd (mac) / Alt held moves freely, past every guide (PowerPoint).
      if (insideGroupId || (e.evt && isSnapOverrideModifier(e.evt))) {
        onDragGuides([])
        return
      }
      // Snap pull is "3 screen px" (PowerPoint-tight; wider bands make the drag feel glued to
      // every neighbour), converted back by the canvas CSS zoom. Narrower than dragDistance on purpose.
      const thr = 3 / Math.max(zoom, 0.1)
      // Multi-select drag: snap the selection bounding box as a whole. All selected
      // nodes fire their own dragmove under the Transformer's proxy drag, but each computes the same snap
      // delta from the same model bounding box + its own fixed offset -> relative positions stay unchanged.
      const bb = multiDrag
        ? selBBox && {
            x: selBBox.x + raw.x - box.x,
            y: selBBox.y + raw.y - box.y,
            w: selBBox.w,
            h: selBBox.h,
          }
        : { ...raw, w: box.w, h: box.h }
      if (!bb) {
        onDragGuides([])
        return
      }
      const exclude = multiDrag ? selectedIds! : [node.sourceId]
      const snap = computeSnap(bb, snapTargets(exclude), thr)
      // The locked axis is pinned to the origin; snapping and guides only apply on the free axis
      const snapX = !lock || lock.dx !== 0
      const snapY = !lock || lock.dy !== 0
      let fx = snapX ? snap.x : null
      let fy = snapY ? snap.y : null
      // Axes not consumed by edge snapping then try equal-spacing (smart guides)
      const indicators: SpacingIndicator[] = []
      if (spacingBoxes && ((snapX && fx == null) || (snapY && fy == null))) {
        const sp = computeSpacingSnap(
          { x: fx ?? bb.x, y: fy ?? bb.y, w: bb.w, h: bb.h },
          spacingBoxes(exclude),
          thr,
        )
        if (snapX && fx == null && sp.x != null) {
          fx = sp.x
          indicators.push(...sp.indicators.filter((i) => i.axis === 'x'))
        }
        if (snapY && fy == null && sp.y != null) {
          fy = sp.y
          indicators.push(...sp.indicators.filter((i) => i.axis === 'y'))
        }
      }
      // an axis no guide caught lands on the grid
      if (snapX && fx == null && gridStep) fx = snapToGridLine(bb.x, gridStep)
      if (snapY && fy == null && gridStep) fy = snapToGridLine(bb.y, gridStep)
      if (fx != null) t.x(raw.x + (fx - bb.x) + box.w / 2)
      if (fy != null) t.y(raw.y + (fy - bb.y) + box.h / 2)
      dragPosRef.current = { x: t.x(), y: t.y() }
      onDragGuides(
        snap.guides.filter((g) => (g.axis === 'v' ? snapX : snapY)),
        indicators,
      )
    },
    onDragEnd: (e: Konva.KonvaEventObject<DragEvent>) => {
      dupKeyCleanupRef.current?.()
      dragPosRef.current = null
      setDupDrag(false)
      onDragGuides([])
      // belt-and-suspenders: a transform flag left set (abnormal exit paths) would freeze the
      // refs-sync effect above and break the next gesture's fold baseline
      transformingRef.current = false
      foldingRef.current = false
      setGestureBox(null)
      if (gestureCancelRef?.current) {
        e.target.position({ x: box.x + box.w / 2, y: box.y + box.h / 2 })
        return
      }
      let dropX = e.target.x() - box.w / 2
      let dropY = e.target.y() - box.h / 2
      // Shift pressed after the last move (still pointer) must still constrain the drop
      if (e.evt?.shiftKey) {
        const lock = constrainAxis(dropX - box.x, dropY - box.y)
        dropX = box.x + lock.dx
        dropY = box.y + lock.dy
      }
      // Ctrl+drag (Option+drag on mac) = duplicate at the drop point; the original snaps back
      // (model unchanged, so the Konva position is restored by hand). A multi-selection collects
      // into one duplicate call; a member's copy joins its group.
      if (e.evt && isDuplicateDragModifier(e.evt) && onDuplicateTo) {
        e.target.position({ x: box.x + box.w / 2, y: box.y + box.h / 2 })
        onDuplicateTo(node.sourceId, dropX - box.x, dropY - box.y)
        return
      }
      onTransform(
        node.sourceId,
        {
          x: dropX,
          y: dropY,
          w: box.w,
          h: box.h,
          rotationDeg: box.rotationDeg,
        },
        undefined,
        insideGroupId,
      )
    },
    onTransformStart: () => {
      transformingRef.current = true
      foldingRef.current = canFoldGesture(livePreview, box.flipH, box.flipV)
      lastPreviewRef.current = 0
      previewSentRef.current = false
      startBoxRef.current = box
      gesturePosRef.current = null
      if (foldingRef.current) setGestureBox({ x: box.x, y: box.y, w: box.w, h: box.h })
    },
    onTransform: (e: Konva.KonvaEventObject<Event>) => {
      // Track the live position first: the preview re-render below re-applies controlled
      // x/y, and the rebase effect restores this value to keep the gesture continuous
      gesturePosRef.current = { x: e.target.x(), y: e.target.y() }
      // Live preview during drag: re-lay out text at the new box size (font size unchanged).
      // Commit width/height only (x/y are managed by the Konva gesture and land in the model with the final commit on release).
      // Offset conversion for flipped elements relies on a one-shot back-calculation at gesture end; preview stays disabled for them.
      if (!livePreview || box.flipH || box.flipV) return
      const t = e.target
      const sx = Math.abs(t.scaleX())
      const sy = Math.abs(t.scaleY())
      if (Math.abs(sx - 1) < 1e-3 && Math.abs(sy - 1) < 1e-3) return // Pure rotation / not scaled
      if (foldingRef.current) {
        // Fold the Transformer's scale into the box at once and reset the node
        // scale (Konva's recommended pattern for text nodes): glyphs keep their
        // true shape for the whole gesture — a scale left sitting on the group
        // stretches every text run until the preview's rebased render lands
        // (observed as the "bounce", stronger the faster the drag). The box
        // center (Konva position with the center pivot) is invariant under the
        // fold, and the Transformer has already adjusted the position for the
        // anchored edge, so x/y stay untouched.
        const folded = foldGestureSize(wRef.current, hRef.current, t.scaleX(), t.scaleY())
        wRef.current = folded.w
        hRef.current = folded.h
        t.width(wRef.current)
        t.height(hRef.current)
        t.scaleX(folded.flipX ? -1 : 1)
        t.scaleY(folded.flipY ? -1 : 1)
        gesturePosRef.current = { x: t.x(), y: t.y() }
        // synchronous per-event render: the drawn frame/hit/content follow the
        // hand at gesture rate; text re-layout still arrives via the throttled preview
        setGestureBox({
          x: t.x() - wRef.current / 2,
          y: t.y() - hRef.current / 2,
          w: wRef.current,
          h: hRef.current,
        })
      }
      const now = performance.now()
      const request = {
        x: box.x,
        y: box.y,
        w: foldingRef.current ? wRef.current : boxRef.current.w * sx,
        h: foldingRef.current ? hRef.current : boxRef.current.h * sy,
        rotationDeg: box.rotationDeg,
      }
      // Leading + trailing throttle: a frame inside the window is remembered as
      // the latest geometry and flushed when the window expires — without the
      // trailing send, a pointer resting mid-drag leaves the content short of
      // the frame (drawn synchronously) until release.
      pendingPreviewRef.current = request
      const sendPending = () => {
        const pending = pendingPreviewRef.current
        pendingPreviewRef.current = null
        if (!pending || !transformingRef.current) return
        previewSentRef.current = true
        onTransform(node.sourceId, pending, true)
      }
      const elapsed = now - lastPreviewRef.current
      if (elapsed >= PREVIEW_THROTTLE_MS) {
        if (previewTimerRef.current != null) {
          window.clearTimeout(previewTimerRef.current)
          previewTimerRef.current = null
        }
        lastPreviewRef.current = now
        sendPending()
      } else if (previewTimerRef.current == null) {
        previewTimerRef.current = window.setTimeout(() => {
          previewTimerRef.current = null
          lastPreviewRef.current = performance.now()
          sendPending()
        }, PREVIEW_THROTTLE_MS - elapsed)
      }
    },
    onTransformEnd: (e: Konva.KonvaEventObject<Event>) => {
      transformingRef.current = false
      // read before the reset: the commit below chooses its size source by this
      const wasFolding = foldingRef.current
      foldingRef.current = false
      if (previewTimerRef.current != null) {
        window.clearTimeout(previewTimerRef.current)
        previewTimerRef.current = null
      }
      pendingPreviewRef.current = null
      setGestureBox(null)
      gesturePosRef.current = null
      const t = e.target
      if (gestureCancelRef?.current) {
        // Live preview frames already wrote intermediate boxes into the model: roll the
        // gesture back (the main process pops the preview's undo snapshot) so nothing remains
        const start = startBoxRef.current
        if (previewSentRef.current) onTransformCancel?.(node.sourceId, start, insideGroupId)
        previewSentRef.current = false
        t.setAttrs({ ...boxPivotProps(start), scaleX: 1, scaleY: 1 })
        t.getLayer()?.batchDraw()
        return
      }
      // commit size: in a fold gesture the box was folded per event (scale is ±1)
      // and the folded size lives in wRef/hRef; otherwise box × live scale, as before
      const committed = commitGestureSize(
        wasFolding ? wRef.current : box.w,
        wasFolding ? hRef.current : box.h,
        t.scaleX(),
        t.scaleY(),
      )
      const cw = committed.w
      const ch = committed.h
      onTransform(
        node.sourceId,
        {
          // The offset point stays the drawn box's center at any scale, so the model's
          // unrotated top-left is always position − half of the NEW size
          x: t.x() - cw / 2,
          y: t.y() - ch / 2,
          w: cw,
          h: ch,
          rotationDeg: t.rotation(),
        },
        undefined,
        insideGroupId,
      )
      t.scaleX(t.scaleX() < 0 ? -1 : 1)
      t.scaleY(t.scaleY() < 0 ? -1 : 1)
    },
  }

  // Group in in-group editing mode: whole-group hit area off, members become interactive NodeViews
  // (geometry commits carry the top-level group's id). A group among the members is open the same
  // way, so a click reaches the object under it, unless that group is itself the selection.
  if (node.type === 'group' && entered) {
    const g = node as GroupRenderNode
    // The DOM text overlay follows a turn but not a flip; ext/chExt scaling is already baked
    // into member geometry (including text layout), so it does not affect overlay alignment.
    const upright = (allowChildTextEdit ?? true) && !box.flipH && !box.flipV
    return (
      <Group id={`node_${node.sourceId}`} {...boxPivotProps(box)}>
        {!insideGroupId && (
          <Rect
            width={box.w}
            height={box.h}
            stroke={CANVAS_COLORS.groupFrame.stroke}
            strokeWidth={1 / Math.max(zoom, 0.1)}
            dash={[3, 3]}
            listening={false}
          />
        )}
        <Group>
          {g.children.map((c) => (
            <NodeView
              key={c.id}
              node={c}
              onSelect={onSelect}
              onEditText={onEditText}
              onTransform={onTransform}
              onEditTableCell={onEditTableCell}
              chartPick={pickFor(c, chartPick)}
              onChartPick={onChartPick}
              onPlayMedia={onPlayMedia}
              onOpenObject={onOpenObject}
              onEditSmartArt={onEditSmartArt}
              onOpenContextTab={onOpenContextTab}
              onDragGuides={onDragGuides}
              gestureCancelRef={gestureCancelRef}
              onTransformCancel={onTransformCancel}
              snapTargets={snapTargets}
              images={images}
              editingText={editingText}
              livePreview={false}
              zoom={zoom}
              multiDrag={(selectedIds?.length ?? 0) > 1 && !!selectedIds?.includes(c.sourceId)}
              selectedIds={selectedIds}
              entered={isEnterable(c) && !selectedIds?.includes(c.sourceId)}
              onEnterGroup={onEnterGroup}
              insideGroupId={insideGroupId ?? node.sourceId}
              allowChildTextEdit={upright}
              suppressClickRef={suppressClickRef}
              selStroke={selStroke}
              selHairline={selHairline}
              selectionLocked={selectionLocked}
            />
          ))}
        </Group>
      </Group>
    )
  }

  const editable = isEditableText(node) && (!insideGroupId || !!allowChildTextEdit)
  const clickOnText = (): boolean => {
    const g = groupRef.current
    const pos = g?.getStage()?.getPointerPosition()
    if (!g || !pos) return false
    const local = g.getAbsoluteTransform().copy().invert().point(pos)
    // NodeBody mirrors the text back, so the point goes the same way into text coordinates
    const p = {
      x: textMirrorsBack(!!box.flipH, !!box.flipV) ? box.w - local.x : local.x,
      y: local.y,
    }
    const z = Math.max(zoom, 0.1)
    return textHitAtPoint(node as ShapeRenderNode, box, p, 4 / z, EDGE_GRIP_PX / z)
  }
  // The member under the pointer, through the groups inside this one (pointer converted to this group's own px)
  const memberUnderPointer = (e: Konva.KonvaEventObject<Event>): string | null => {
    const p = e.target.getStage()?.getPointerPosition()
    if (!p || !groupRef.current) return null
    const local = groupRef.current.getAbsoluteTransform().copy().invert().point(p)
    return memberAt(node as GroupRenderNode, local.x, local.y)?.sourceId ?? null
  }
  // Double-click a group = enter in-group editing and select the member hit by the double-click
  const onGroupDblClick = (e: Konva.KonvaEventObject<Event>) => {
    onEnterGroup?.(insideGroupId ?? node.sourceId, memberUnderPointer(e))
  }
  // Table: the hit cell is resolved in table-local coordinates, regardless of rotation/flip.
  const tableCellHit = (e: Konva.KonvaEventObject<Event>) => {
    if (node.type !== 'table') return null
    const pos = e.target.getStage()?.getPointerPosition()
    return pos ? tableCellAtPoint(node, tableLocalPointFromStage(pos, box, CANVAS_BLEED)) : null
  }
  const smartArtPathAt = (e: Konva.KonvaEventObject<Event>): number[] | null => {
    const diagram = diagramOf(node)
    const pos = e.target.getStage()?.getPointerPosition()
    const local = diagram && pos ? tableLocalPointFromStage(pos, box, CANVAS_BLEED) : null
    return diagram && local ? smartArtNodeAt(diagram, local.x, local.y) : null
  }
  const smartArtSlotAt = (e: Konva.KonvaEventObject<Event>) => {
    const diagram = diagramOf(node)
    const pos = e.target.getStage()?.getPointerPosition()
    const local = diagram && pos ? tableLocalPointFromStage(pos, box, CANVAS_BLEED) : null
    return diagram && local ? emptySlotAt(diagram, local.x, local.y) : null
  }
  // Text edit > enter group > edit cell > media playback > the object's contextual tab (PowerPoint)
  const onNodeDblClick = (e: Konva.KonvaEventObject<Event>, caret?: EditCaret) => {
    const cell = tableCellHit(e)
    const action = dblClickActionFor(node, {
      editable,
      insideGroup: !!insideGroupId,
      canEnterGroup: !!onEnterGroup,
      canPlayMedia: !!onPlayMedia,
      canOpenObject: !!onOpenObject,
      canEditSmartArt: !!onEditSmartArt,
      hitCell: !!cell,
    })
    if (!action) return
    if (action.kind === 'editText') onEditText(node.sourceId, caret)
    else if (action.kind === 'enterGroup') onGroupDblClick(e)
    else if (action.kind === 'editCell') onEditTableCell(node.sourceId, cell!.row, cell!.col)
    else if (action.kind === 'playMedia') onPlayMedia!(node.sourceId)
    else if (action.kind === 'openObject') onOpenObject!(node.sourceId)
    else if (action.kind === 'editSmartArt') {
      const pos = e.target.getStage()?.getPointerPosition()
      onEditSmartArt!(
        node.sourceId,
        smartArtPathAt(e) ?? undefined,
        pos ? tableLocalPointFromStage(pos, box, CANVAS_BLEED) : undefined,
      )
    } else onOpenContextTab?.(action.tab, action.formatPane, node.sourceId)
  }
  // Empty placeholder: canvas draws a gray click hint (edit canvas only, not in thumbnails/export)
  const phPrompt = (() => {
    if (hidePhPrompts) return null
    if (node.type !== 'shape' && node.type !== 'text') return null
    const sh = node as ShapeRenderNode
    if (!isPromptPlaceholder(sh)) return null
    if (editingText && editingText.sourceId === node.sourceId) return null
    const kind = sh.placeholder
    return t(
      kind === 'subTitle'
        ? 'appPhPromptSubtitle'
        : kind === 'body'
          ? 'appPhPromptBody'
          : 'appPhPromptTitle',
    )
  })()
  return (
    <>
      {/* Duplicate drag: the original stays rendered at the source position while the dragged ghost travels */}
      {dupDragging && <StaticNode key="ghost-src" node={node} images={images} />}
      <Group
        key="node"
        ref={groupRef}
        opacity={dupDragging ? 0.5 : 1}
        {...common}
        onDblClick={(e: Konva.KonvaEventObject<MouseEvent>) =>
          onNodeDblClick(e, { x: e.evt.clientX, y: e.evt.clientY, select: 'word' })
        }
        onDblTap={onNodeDblClick}
      >
        {/* The selection frame is grabbable a few screen px around the box: half of the hairline border
            lies outside the shape, so a pointer on it would otherwise miss and fall back to the arrow */}
        {selected && draggable && !isConnectorNode(node) && (
          <Rect
            width={box.w}
            height={box.h}
            stroke="transparent"
            strokeWidth={0}
            hitStrokeWidth={(2 * EDGE_GRIP_PX) / Math.max(zoom, 0.1)}
          />
        )}
        {/* group children don't take hits (listening=false); add a transparent hit area so the whole group can be selected/dragged */}
        {node.type === 'group' && <Rect width={box.w} height={box.h} fill="transparent" />}
        <NodeBody
          node={node}
          images={images}
          hideText={!!editingText && editingText.sourceId === node.sourceId && !editingText.cell}
          hideCellText={
            editingText && editingText.sourceId === node.sourceId ? editingText.cell : undefined
          }
        />
        {gridlines.map((points, i) => (
          <Line
            key={`gridline_${i}`}
            points={points}
            stroke={CANVAS_COLORS.tableGridline.stroke}
            strokeWidth={chromeHairline(zoom)}
            strokeScaleEnabled={false}
            dash={[3, 3]}
            listening={false}
          />
        ))}
        {node.type === 'table' &&
          tableRange &&
          cellsInRange(node.cells, tableRange).map((c) => (
            <Rect
              key={`cellsel_${c.row}_${c.col}`}
              x={c.x}
              y={c.y}
              width={c.w}
              height={c.h}
              fill={CANVAS_COLORS.cellSelection.fill}
              listening={false}
            />
          ))}
        {emptySmartArtNodes(hidePhPrompts ? null : diagramOf(node)).map((n, i) => (
          <Text
            key={`smartartprompt_${i}`}
            text={t('ribbonSmartArtTextPlaceholder')}
            x={n.x}
            y={n.y}
            width={n.w}
            height={n.h}
            align="center"
            verticalAlign="middle"
            fontSize={Math.max(8, Math.min(24, n.h * 0.3, n.w * 0.18))}
            fill={CANVAS_COLORS.smartArtPrompt.fill}
            listening={false}
          />
        ))}
        {emptySmartArtLines(hidePhPrompts ? null : diagramOf(node)).map((line, i) => (
          <Text
            key={`smartartfirstline_${i}`}
            text={t('ribbonSmartArtTextPlaceholder')}
            x={line.x}
            y={line.y}
            width={line.w}
            height={line.h}
            align={line.align}
            verticalAlign="middle"
            fontSize={line.fontSize}
            fill={CANVAS_COLORS.smartArtPrompt.fill}
            listening={false}
          />
        ))}
        {diagramOf(node)
          ?.smartArt.slots?.filter((slot) => !slot.filled)
          .map((slot, i) => {
            const icon = slotIconBox(slot)
            return (
              <Path
                key={`smartartslot_${i}`}
                x={icon.x}
                y={icon.y}
                data={PICTURE_ICON_PATH}
                scaleX={icon.size / PICTURE_ICON_BOX}
                scaleY={icon.size / PICTURE_ICON_BOX}
                fill={CANVAS_COLORS.smartArtPicture.fill}
                fillRule="evenodd"
                stroke={CANVAS_COLORS.smartArtPicture.halo}
                strokeWidth={1}
                listening={false}
              />
            )
          })}
        {smartArtPick &&
          diagramOf(node)
            ?.smartArt.nodes.filter((n) => samePath(n.path, smartArtPick.path))
            .map((n, i) => (
              <Rect
                key={`smartartpick_${i}`}
                x={n.x + n.w / 2}
                y={n.y + n.h / 2}
                offsetX={n.w / 2}
                offsetY={n.h / 2}
                width={n.w}
                height={n.h}
                rotation={n.rot ?? 0}
                stroke={CANVAS_COLORS.smartArtPick.stroke}
                strokeWidth={chromeHairline(zoom)}
                strokeScaleEnabled={false}
                dash={[4, 3]}
                listening={false}
              />
            ))}
        {node.type === 'chart' &&
          chartPick &&
          pickedMarks(node, chartPick)
            .flatMap(pickHandles)
            .map((p, i) => (
              <Circle
                key={`chartpick_${i}`}
                x={p.x}
                y={p.y}
                radius={3.5 / Math.max(zoom, 0.1)}
                fill={CANVAS_COLORS.chartPick.fill}
                stroke={CANVAS_COLORS.chartPick.stroke}
                strokeWidth={1 / Math.max(zoom, 0.1)}
                listening={false}
              />
            ))}
        {/* Multi-select: PowerPoint-style per-element border so every selected element is visibly selected
          (the shared Transformer only draws one combined box). Lives inside the node group so it follows drags/transforms. */}
        {multiDrag && !isConnectorNode(node) && (
          <Rect
            width={box.w}
            height={box.h}
            stroke={selStroke}
            strokeWidth={selHairline ?? chromeHairline(zoom)}
            strokeScaleEnabled={false}
            listening={false}
          />
        )}
        {/* Duplicate-drag ghost: dashed frame marks the travelling copy */}
        {dupDragging && (
          <Rect
            width={box.w}
            height={box.h}
            stroke={selStroke}
            strokeWidth={selHairline ?? chromeHairline(zoom)}
            strokeScaleEnabled={false}
            dash={[4, 4]}
            listening={false}
          />
        )}
        {phPrompt &&
          (() => {
            const sh = node as ShapeRenderNode
            const ins = sh.text?.insets ?? { l: 8, t: 4, r: 8, b: 4 }
            return (
              <Text
                text={phPrompt}
                x={ins.l}
                y={ins.t}
                width={Math.max(box.w - ins.l - ins.r, 20)}
                height={Math.max(box.h - ins.t - ins.b, 16)}
                align={sh.placeholder === 'body' ? 'left' : 'center'}
                verticalAlign={sh.text?.anchor ?? (sh.placeholder === 'body' ? 'top' : 'middle')}
                fontSize={Math.min(28, Math.max(14, box.h * 0.22))}
                fill={CANVAS_COLORS.placeholderPrompt.fill}
              />
            )
          })()}
      </Group>
    </>
  )
}

// Vertical/horizontal alignment offsets are already baked into glyph coordinates by pptx-render's layoutText; the renderer draws what it gets.
// Fallback reference (the Transformer frame still needs ShapeRenderNode type semantics)
export type { ShapeRenderNode }
