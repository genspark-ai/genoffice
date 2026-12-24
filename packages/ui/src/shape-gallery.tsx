/**
 * Shared shape-gallery definitions for the office apps: one list of preset
 * shapes (grouped like PowerPoint's Shapes dropdown) and one geometry source
 * for previews and CSS clips, so every app's gallery shows the same shapes
 * with the same silhouettes. Label keys are the shared ribbonShape* i18n ids;
 * each app resolves them through its own strings table.
 */
// Deep import: preset-geometry is dependency-free, keeping the heavy render/engine
// sources out of every consumer app's type graph
import {
  actionButtonPath,
  isPillPreset,
  presetPath,
  presetPolygon,
} from '@genoffice/pptx-render/preset-geometry'

export interface ShapeGalleryShape {
  prst: string
  labelKey: string
}

export interface ShapeGalleryGroup {
  groupKey: string
  shapes: ShapeGalleryShape[]
}

const s = (prst: string, labelKey: string): ShapeGalleryShape => ({ prst, labelKey })

/** The canonical gallery (the full 104-preset cross-app set): groups → shapes, in display order. */
export const SHAPE_GALLERY_GROUPS: ShapeGalleryGroup[] = [
  {
    groupKey: 'ribbonShapeGroupLines',
    shapes: [
      s('line', 'ribbonShapeLine'),
      s('lineArrow', 'ribbonShapeLineArrow'),
      s('lineArrowDouble', 'ribbonShapeLineArrowDouble'),
      s('lineBent', 'ribbonShapeLineBent'),
      s('lineCurved', 'ribbonShapeLineCurved'),
    ],
  },
  {
    groupKey: 'ribbonShapeGroupRects',
    shapes: [
      s('rect', 'ribbonShapeRect'),
      s('roundRect', 'ribbonShapeRoundRect'),
      s('snip1Rect', 'ribbonShapeSnip1Rect'),
      s('snip2SameRect', 'ribbonShapeSnip2SameRect'),
      s('snip2DiagRect', 'ribbonShapeSnip2DiagRect'),
      s('snipRoundRect', 'ribbonShapeSnipRoundRect'),
      s('round1Rect', 'ribbonShapeRound1Rect'),
      s('round2SameRect', 'ribbonShapeRound2SameRect'),
      s('round2DiagRect', 'ribbonShapeRound2DiagRect'),
    ],
  },
  {
    groupKey: 'ribbonShapeGroupBasic',
    shapes: [
      s('ellipse', 'ribbonShapeEllipse'),
      s('triangle', 'ribbonShapeTriangle'),
      s('rtTriangle', 'ribbonShapeRtTriangle'),
      s('parallelogram', 'ribbonShapeParallelogram'),
      s('trapezoid', 'ribbonShapeTrapezoid'),
      s('diamond', 'ribbonShapeDiamond'),
      s('pentagon', 'ribbonShapePentagon'),
      s('hexagon', 'ribbonShapeHexagon'),
      s('octagon', 'ribbonShapeOctagon'),
      s('plus', 'ribbonShapePlus'),
      s('mathPlus', 'ribbonShapeMathPlus'),
      s('pie', 'ribbonShapePie'),
      s('chord', 'ribbonShapeChord'),
      s('teardrop', 'ribbonShapeTeardrop'),
      s('frame', 'ribbonShapeFrame'),
      s('halfFrame', 'ribbonShapeHalfFrame'),
      s('corner', 'ribbonShapeCorner'),
      s('diagStripe', 'ribbonShapeDiagStripe'),
      s('donut', 'ribbonShapeDonut'),
      s('noSmoking', 'ribbonShapeNoSmoking'),
      s('blockArc', 'ribbonShapeBlockArc'),
      s('foldedCorner', 'ribbonShapeFoldedCorner'),
      s('bevel', 'ribbonShapeBevel'),
      s('cube', 'ribbonShapeCube'),
      s('can', 'ribbonShapeCan'),
      s('lightningBolt', 'ribbonShapeLightningBolt'),
      s('heart', 'ribbonShapeHeart'),
      s('sun', 'ribbonShapeSun'),
      s('moon', 'ribbonShapeMoon'),
      s('cloud', 'ribbonShapeCloud'),
      s('arc', 'ribbonShapeArc'),
      s('plaque', 'ribbonShapePlaque'),
      s('smileyFace', 'ribbonShapeSmileyFace'),
      s('leftBracket', 'ribbonShapeLeftBracket'),
      s('rightBracket', 'ribbonShapeRightBracket'),
      s('leftBrace', 'ribbonShapeLeftBrace'),
      s('rightBrace', 'ribbonShapeRightBrace'),
    ],
  },
  {
    groupKey: 'ribbonShapeGroupArrows',
    shapes: [
      s('rightArrow', 'ribbonShapeRightArrow'),
      s('leftArrow', 'ribbonShapeLeftArrow'),
      s('upArrow', 'ribbonShapeUpArrow'),
      s('downArrow', 'ribbonShapeDownArrow'),
      s('leftRightArrow', 'ribbonShapeLeftRightArrow'),
      s('upDownArrow', 'ribbonShapeUpDownArrow'),
      s('quadArrow', 'ribbonShapeQuadArrow'),
      s('bentArrow', 'ribbonShapeBentArrow'),
      s('uturnArrow', 'ribbonShapeUturnArrow'),
      s('curvedRightArrow', 'ribbonShapeCurvedRightArrow'),
      s('stripedRightArrow', 'ribbonShapeStripedRightArrow'),
      s('notchedRightArrow', 'ribbonShapeNotchedRightArrow'),
      s('chevron', 'ribbonShapeChevron'),
      s('homePlate', 'ribbonShapeHomePlate'),
    ],
  },
  {
    groupKey: 'ribbonShapeGroupStars',
    shapes: [
      s('star4', 'ribbonShapeStar4'),
      s('star5', 'ribbonShapeStar5'),
      s('star6', 'ribbonShapeStar6'),
      s('star7', 'ribbonShapeStar7'),
      s('star8', 'ribbonShapeStar8'),
      s('star10', 'ribbonShapeStar10'),
      s('star12', 'ribbonShapeStar12'),
      s('star16', 'ribbonShapeStar16'),
      s('star24', 'ribbonShapeStar24'),
      s('star32', 'ribbonShapeStar32'),
      s('irregularSeal1', 'ribbonShapeIrregularSeal1'),
      s('irregularSeal2', 'ribbonShapeIrregularSeal2'),
      s('ribbon', 'ribbonShapeRibbon'),
      s('ribbon2', 'ribbonShapeRibbon2'),
      s('wave', 'ribbonShapeWave'),
      s('doubleWave', 'ribbonShapeDoubleWave'),
    ],
  },
  {
    groupKey: 'ribbonShapeGroupFlowchart',
    shapes: [
      s('flowChartProcess', 'ribbonShapeFlowProcess'),
      s('flowChartAlternateProcess', 'ribbonShapeFlowAlternateProcess'),
      s('flowChartDecision', 'ribbonShapeFlowDecision'),
      s('flowChartPredefinedProcess', 'ribbonShapeFlowPredefinedProcess'),
      s('flowChartInternalStorage', 'ribbonShapeFlowInternalStorage'),
      s('flowChartDocument', 'ribbonShapeFlowDocument'),
      s('flowChartMultidocument', 'ribbonShapeFlowMultidocument'),
      s('flowChartTerminator', 'ribbonShapeFlowTerminator'),
      s('flowChartPreparation', 'ribbonShapeFlowPreparation'),
      s('flowChartManualInput', 'ribbonShapeFlowManualInput'),
      s('flowChartManualOperation', 'ribbonShapeFlowManualOperation'),
      s('flowChartConnector', 'ribbonShapeFlowConnector'),
      s('flowChartOffpageConnector', 'ribbonShapeFlowOffpageConnector'),
      s('flowChartMagneticDisk', 'ribbonShapeFlowMagneticDisk'),
      s('flowChartMagneticDrum', 'ribbonShapeFlowMagneticDrum'),
      s('flowChartDisplay', 'ribbonShapeFlowDisplay'),
      s('flowChartDelay', 'ribbonShapeFlowDelay'),
      s('flowChartOr', 'ribbonShapeFlowOr'),
      s('flowChartCollate', 'ribbonShapeFlowCollate'),
      s('flowChartSort', 'ribbonShapeFlowSort'),
      s('flowChartExtract', 'ribbonShapeFlowExtract'),
      s('flowChartMerge', 'ribbonShapeFlowMerge'),
      s('flowChartSummingJunction', 'ribbonShapeFlowSummingJunction'),
      s('flowChartPunchedTape', 'ribbonShapeFlowPunchedTape'),
    ],
  },
  {
    groupKey: 'ribbonShapeGroupCallouts',
    shapes: [
      s('wedgeRectCallout', 'ribbonShapeWedgeRectCallout'),
      s('wedgeRoundRectCallout', 'ribbonShapeWedgeRoundRectCallout'),
      s('wedgeEllipseCallout', 'ribbonShapeWedgeEllipseCallout'),
      s('cloudCallout', 'ribbonShapeCloudCallout'),
    ],
  },
]

const R = (v: number) => Math.round(v * 100) / 100

function polygonPathD(pts: number[]): string {
  const parts: string[] = []
  for (let i = 0; i < pts.length; i += 2) {
    parts.push(`${i === 0 ? 'M' : 'L'} ${R(pts[i]!)} ${R(pts[i + 1]!)}`)
  }
  return parts.join(' ') + ' Z'
}

function roundRectPathD(w: number, h: number, r: number): string {
  return (
    `M ${R(r)} 0 L ${R(w - r)} 0 A ${R(r)} ${R(r)} 0 0 1 ${R(w)} ${R(r)} L ${R(w)} ${R(h - r)} ` +
    `A ${R(r)} ${R(r)} 0 0 1 ${R(w - r)} ${R(h)} L ${R(r)} ${R(h)} A ${R(r)} ${R(r)} 0 0 1 0 ${R(h - r)} ` +
    `L 0 ${R(r)} A ${R(r)} ${R(r)} 0 0 1 ${R(r)} 0 Z`
  )
}

/** Open V arrowhead stroke at (x2,y2), pointing away from (x1,y1). */
function arrowHeadD(x1: number, y1: number, x2: number, y2: number, len: number): string {
  const dx = x2 - x1
  const dy = y2 - y1
  const l = Math.hypot(dx, dy) || 1
  const ux = dx / l
  const uy = dy / l
  const bx = x2 - ux * len
  const by = y2 - uy * len
  const wl = len * 0.6
  return `M ${R(bx - uy * wl)} ${R(by + ux * wl)} L ${R(x2)} ${R(y2)} L ${R(bx + uy * wl)} ${R(by - ux * wl)}`
}

/**
 * Preset name → SVG path data (local w×h box), same resolution order as the
 * slides canvas renderer: polygon channel → path channel → pill → native
 * primitives. Returns null for presets none of the channels cover.
 */
export function shapePreviewPath(prst: string, w: number, h: number): string | null {
  if (prst === 'line' || prst === 'lineArrow' || prst === 'lineArrowDouble') {
    const parts = [`M 0 ${R(h)} L ${R(w)} 0`]
    const len = Math.min(w, h) * 0.35
    if (prst !== 'line') parts.push(arrowHeadD(0, h, w, 0, len))
    if (prst === 'lineArrowDouble') parts.push(arrowHeadD(w, 0, 0, h, len))
    return parts.join(' ')
  }
  if (prst === 'lineBent') {
    // Elbow connector preview: bentConnector3 default shape (adj1 = 50%)
    return `M 0 ${R(h)} L ${R(w / 2)} ${R(h)} L ${R(w / 2)} 0 L ${R(w)} 0`
  }
  if (prst === 'lineCurved') {
    // Curved connector preview: S curve between opposite corners
    return `M 0 ${R(h)} C ${R(w * 0.6)} ${R(h)} ${R(w * 0.4)} 0 ${R(w)} 0`
  }
  const poly = presetPolygon(prst, w, h)
  if (poly) return polygonPathD(poly)
  const path = presetPath(prst, w, h) ?? actionButtonPath(prst, w, h)
  if (path)
    return [path.path, path.fillPath, path.strokePath, path.shadePath].filter(Boolean).join(' ')
  // Alternate Process is a rounded rectangle, not a pill like Terminator
  if (prst === 'roundRect' || prst === 'flowChartAlternateProcess')
    return roundRectPathD(w, h, Math.min(w, h) * 0.16667)
  if (isPillPreset(prst)) return roundRectPathD(w, h, Math.min(w, h) / 2)
  if (prst === 'ellipse') {
    const rx = w / 2
    const ry = h / 2
    return `M 0 ${R(ry)} A ${R(rx)} ${R(ry)} 0 1 1 ${R(w)} ${R(ry)} A ${R(rx)} ${R(ry)} 0 1 1 0 ${R(ry)} Z`
  }
  if (prst === 'rect' || prst === 'flowChartProcess')
    return `M 0 0 L ${R(w)} 0 L ${R(w)} ${R(h)} L 0 ${R(h)} Z`
  return null
}

/**
 * Preview box for a prst, in the proportions Word's gallery draws it at:
 * flowchart nodes are flat (also disambiguates them from diamond/ellipse);
 * a double arrow squeezed into a square loses its shaft and reads as a
 * diamond, so it is drawn long; ribbons and waves are wide banners.
 */
const PREVIEW_ASPECT: Record<string, [number, number]> = {
  leftRightArrow: [1, 0.5],
  upDownArrow: [0.5, 1],
  ribbon: [1, 0.6],
  ribbon2: [1, 0.6],
  wave: [1, 0.66],
  doubleWave: [1, 0.66],
  curvedRightArrow: [0.72, 1],
}

/** callouts whose tail reaches past the body: the body shrinks so the tail fits the cell */
const CALLOUT_TAIL = new Set([
  'wedgeRectCallout',
  'wedgeRoundRectCallout',
  'wedgeEllipseCallout',
  'cloudCallout',
])
/** the default tail tip sits 1.125 body-heights down (adj2 = 62500) */
const CALLOUT_REACH = 1.125
const CALLOUT_BODY = 0.78

export function shapePreviewBox(prst: string, size: number): { w: number; h: number } {
  if (prst.startsWith('flowChart')) return { w: size, h: size * 0.62 }
  if (CALLOUT_TAIL.has(prst)) return { w: size, h: size * CALLOUT_BODY }
  const [aw, ah] = PREVIEW_ASPECT[prst] ?? [1, 1]
  return { w: size * aw, h: size * ah }
}

/** where the w×h box sits in the size×size cell: centred, a callout with its tail */
function previewOffset(prst: string, size: number, w: number, h: number): [number, number] {
  const extent = CALLOUT_TAIL.has(prst) ? h * CALLOUT_REACH : h
  return [(size - w) / 2, (size - extent) / 2]
}

/**
 * Word's Curved Right Arrow: a band sweeping down the left side of an ellipse,
 * the head at its lower end pointing right. The shared preset path is a rough
 * stand-in that reads as a hook at gallery size, so the gallery draws this.
 */
function curvedRightArrowPreview(w: number, h: number): string {
  const yc = 0.4 * h
  const t = 0.32 * w
  const head = 0.42 * w
  const wing = 0.17 * h
  const xA = w - head
  const onEllipse = (rx: number, ry: number) => {
    const c = (xA - w) / rx
    return yc + ry * Math.sqrt(Math.max(0, 1 - c * c))
  }
  const yO = onEllipse(w, yc)
  const yI = onEllipse(w - t, yc - t)
  return (
    `M ${R(w)} 0 A ${R(w)} ${R(yc)} 0 0 0 ${R(xA)} ${R(yO)} ` +
    `L ${R(xA)} ${R(yO + wing)} L ${R(w)} ${R((yO + yI) / 2)} L ${R(xA)} ${R(yI - wing)} ` +
    `L ${R(xA)} ${R(yI)} A ${R(w - t)} ${R(yc - t)} 0 0 1 ${R(w)} ${R(t)} Z`
  )
}

/**
 * Word's ribbon banners at gallery size: the two ends (notched outer edges)
 * tucked behind a wide front panel, all in one ink; a thin outline round the
 * panel separates it from the ends so it does not read as one blob.
 * `ribbon` lifts the panel above the ends, `ribbon2` drops it below.
 */
function ribbonPreview(prst: string, w: number, h: number): { back: string; front: string } {
  const up = prst === 'ribbon'
  const Y = (v: number) => R((up ? v : 1 - v) * h)
  const end = (x0: number, x1: number, notch: number) =>
    `M ${R(x0 * w)} ${Y(0.25)} L ${R(x1 * w)} ${Y(0.25)} L ${R(x1 * w)} ${Y(1)} ` +
    `L ${R(x0 * w)} ${Y(1)} L ${R(notch * w)} ${Y(0.625)} Z`
  return {
    back: `${end(0, 0.25, 0.1)} ${end(1, 0.75, 0.9)}`,
    front:
      `M ${R(0.14 * w)} ${Y(0)} L ${R(0.86 * w)} ${Y(0)} L ${R(0.86 * w)} ${Y(0.75)} ` +
      `L ${R(0.14 * w)} ${Y(0.75)} Z`,
  }
}

/** parts that overlap on purpose (a tail over its bubble, a banner over its ends): filled as one */
const NONZERO_FILL = new Set(['ribbon', 'ribbon2', ...CALLOUT_TAIL])
/** line-only parts outside the silhouette (the pages behind a multidocument): drawn in ink */
const OUTER_STROKE = new Set(['flowChartMultidocument'])

/**
 * The preset split the way Word's gallery paints it: `fill` is the solid
 * silhouette, `stroke` the line-only parts (connectors, brackets, arcs, the
 * inner lines of a cube or a frame), `shade` an action button's glyph.
 */
export function shapePreviewParts(
  prst: string,
  w: number,
  h: number,
): { fill?: string; stroke?: string; shade?: string } {
  if (prst.startsWith('line')) {
    const d = shapePreviewPath(prst, w, h)
    return d ? { stroke: d } : {}
  }
  if (prst === 'curvedRightArrow') return { fill: curvedRightArrowPreview(w, h) }
  const path = presetPolygon(prst, w, h)
    ? null
    : (presetPath(prst, w, h) ?? actionButtonPath(prst, w, h))
  if (path) {
    const fill = [path.path, path.fillPath].filter(Boolean).join(' ')
    // an absent part is left out, not set to undefined (exactOptionalPropertyTypes)
    return {
      ...(fill ? { fill } : {}),
      ...(path.strokePath ? { stroke: path.strokePath } : {}),
      ...(path.shadePath ? { shade: path.shadePath } : {}),
    }
  }
  const d = shapePreviewPath(prst, w, h)
  return d ? { fill: d } : {}
}

/**
 * Gallery cell: the preset geometry (matches the inserted shape). Outline by
 * default; `filled` paints it as Word's gallery does, a solid silhouette in
 * the current colour with only the line-only parts stroked.
 */
export function ShapePreview({
  prst,
  size = 18,
  filled = false,
}: {
  prst: string
  size?: number
  filled?: boolean
}) {
  const { w, h } = shapePreviewBox(prst, size)
  const [ox, oy] = previewOffset(prst, size, w, h)
  const viewBox = `${-1 - ox} ${-1 - oy} ${size + 2} ${size + 2}`
  if (filled && (prst === 'ribbon' || prst === 'ribbon2')) {
    const r = ribbonPreview(prst, w, h)
    return (
      <svg width={size} height={size} viewBox={viewBox} aria-hidden>
        <path d={r.back} fill="currentColor" />
        <path d={r.front} fill="currentColor" stroke="var(--surface)" strokeWidth={0.8} />
      </svg>
    )
  }
  if (filled) {
    const p = shapePreviewParts(prst, w, h)
    const inked = !p.fill || OUTER_STROKE.has(prst)
    return (
      <svg width={size} height={size} viewBox={viewBox} aria-hidden>
        {p.fill ? (
          <path
            d={p.fill}
            fill="currentColor"
            fillRule={NONZERO_FILL.has(prst) ? 'nonzero' : 'evenodd'}
          />
        ) : null}
        {p.shade ? <path d={p.shade} fill="var(--surface)" fillOpacity={0.85} /> : null}
        {p.stroke ? (
          <path
            d={p.stroke}
            fill="none"
            stroke={inked ? 'currentColor' : 'var(--surface)'}
            strokeWidth={inked ? 1.4 : 1.1}
            strokeLinejoin="round"
            strokeLinecap="round"
          />
        ) : null}
      </svg>
    )
  }
  const d =
    prst === 'curvedRightArrow' ? curvedRightArrowPreview(w, h) : shapePreviewPath(prst, w, h)
  return (
    <svg width={size} height={size} viewBox={viewBox} aria-hidden>
      {d ? (
        <path d={d} fill="none" stroke="currentColor" strokeWidth={1.2} strokeLinejoin="round" />
      ) : null}
    </svg>
  )
}

/**
 * CSS clip for rendering a filled prstGeom shape as a plain DOM box (docs
 * pages): polygon presets clip with size-independent percentages; path-channel
 * presets need the box size for an absolute path() clip. roundRect/ellipse
 * stay border-radius so CSS borders keep working. Returns undefined when the
 * geometry channels don't cover the preset (callers fall back to a plain box).
 */
export function shapeClipCss(
  prst: string,
  wPx?: number,
  hPx?: number,
): { clipPath?: string; borderRadius?: string } | undefined {
  if (prst === 'rect') return undefined
  if (prst === 'roundRect') return { borderRadius: '12%' }
  if (prst === 'ellipse') return { borderRadius: '50%' }
  if (isPillPreset(prst)) return { borderRadius: '9999px' }
  const poly = presetPolygon(prst, 100, 100)
  if (poly) {
    const pts: string[] = []
    for (let i = 0; i < poly.length; i += 2) pts.push(`${R(poly[i]!)}% ${R(poly[i + 1]!)}%`)
    return { clipPath: `polygon(${pts.join(', ')})` }
  }
  const w = wPx ?? 100
  const h = hPx ?? 100
  const path = presetPath(prst, w, h)
  if (path) {
    const d = path.fillPath ?? path.path
    if (d) return { clipPath: `path('${d}')` }
  }
  return undefined
}
