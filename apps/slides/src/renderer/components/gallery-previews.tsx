/**
 * Geometry-driven gallery previews. The shape geometry/preview implementation
 * is shared across apps via @genoffice/ui (re-exported here for existing
 * imports); SmartArt thumbs reuse the engine's layout math so preview and
 * insert result always match.
 */
import { useId } from 'react'
import { shapePreviewPath } from '@genoffice/ui'
import { dgmLayoutBoxes } from '../../../../../packages/pptx-engine/src/dgm-layouts'
import {
  layoutShapes,
  REAL_DIAGRAM_LAYOUTS,
  SMARTART_PALETTE,
  type SmartArtChoice,
  type SmartArtLayout,
} from '../../../../../packages/pptx-engine/src/smartart-layout'

export { ShapePreview, shapePreviewBox, shapePreviewPath } from '@genoffice/ui'

type DgmLayout = Parameters<typeof dgmLayoutBoxes>[0]

/** Same virtual canvas scale as real insertion (EMU) so layout ratios/minimums behave identically. */
const SA_CX = 4800000
const SA_CY = 3000000
/** Node counts mirror SMARTART_GALLERY defaultItems */
const SA_ITEMS: Record<SmartArtChoice, number> = {
  verticalBlockList: 3,
  horizontalBulletList: 3,
  verticalChevronList: 3,
  chevronList: 3,
  continuousBlockProcess: 3,
  pyramidList: 3,
  basicTimeline: 3,
  targetList: 3,
  basicTarget: 3,
  hierarchyList: 3,
  radialList: 3,
  verticalPictureAccentList: 3,
  continuousPictureList: 3,
  bendingPictureAccentList: 3,
  list: 3,
  process: 4,
  cycle: 4,
  hierarchy: 4,
  pyramid: 3,
  matrix: 4,
  venn: 3,
}

// how much of the first accent a shape of a real diagram keeps: arrows and backdrops are lighter
const REAL_ALPHA = {
  node: undefined,
  detail: undefined,
  link: 0.6,
  back: 0.4,
  pale: 0.4,
  light: 0.9,
  line: undefined,
} as const
// a light box of a diagram is the slide's own white under an outline in the accent
const LIGHT_BOX = '#FFFFFF'

// the layouts whose text boxes show nothing of their own, and whose nodes lie on one another
const BARE_TEXT: ReadonlySet<string> = new Set(['basicTimeline', 'targetList', 'basicTarget'])
const RINGED: ReadonlySet<string> = new Set(['targetList', 'basicTarget'])

/** A line across its box, a half circle, a trapezoid: what the shape gallery has no path for */
function ownPath(b: {
  prst: string
  cx: number
  cy: number
  adj?: number
  flipV?: boolean
  path?: ReadonlyArray<readonly [number, number]>
}): string | null {
  if (b.path) return b.path.map(([x, y], i) => `${i ? 'L' : 'M'}${x},${y}`).join(' ')
  if (b.prst === 'line') return b.flipV ? `M0,${b.cy} L${b.cx},0` : `M0,0 L${b.cx},${b.cy}`
  if (b.prst === 'round2SameRect') {
    const r = 0.08 * Math.min(b.cx, b.cy)
    return `M0,${b.cy} L0,${r} Q0,0 ${r},0 L${b.cx - r},0 Q${b.cx},0 ${b.cx},${r} L${b.cx},${b.cy} Z`
  }
  if (b.prst === 'pie') return `M${b.cx / 2},0 A${b.cx / 2},${b.cy / 2} 0 0 0 ${b.cx / 2},${b.cy} Z`
  return b.prst === 'trapezoid' && b.adj != null ? trapezoidPath(b) : null
}

/** A level of a pyramid: a trapezoid whose top is in by its adjustment of the shorter side */
function trapezoidPath(b: { cx: number; cy: number; adj?: number }): string {
  const inset = ((b.adj ?? 0) / 100000) * Math.min(b.cx, b.cy)
  return `M0,${b.cy} L${inset},0 L${b.cx - inset},0 L${b.cx},${b.cy} Z`
}

export function smartArtPreviewShapes(layout: SmartArtChoice): Array<{
  d: string
  color: string
  x: number
  y: number
  alpha?: number
  stroke?: string
  rot?: { deg: number; cx: number; cy: number }
}> {
  // a real diagram is drawn by its own layout, in the first accent
  const real = (REAL_DIAGRAM_LAYOUTS as Partial<Record<SmartArtChoice, DgmLayout>>)[layout]
  if (real) {
    // circles that overlap show each other through
    const nodeAlpha = real === 'basicVenn' ? 0.5 : undefined
    const accent = `#${SMARTART_PALETTE[0]}`
    const boxes = dgmLayoutBoxes(real, SA_ITEMS[layout], SA_CX, SA_CY).filter(
      (b) => !(b.kind === 'detail' && BARE_TEXT.has(real)),
    )
    return boxes.map((b) => ({
      d: ownPath(b) ?? shapePreviewPath(b.prst, b.cx, b.cy) ?? '',
      color: b.kind === 'light' ? LIGHT_BOX : b.kind === 'line' ? 'none' : accent,
      ...(b.kind === 'light' || b.kind === 'line'
        ? { stroke: accent }
        : b.photo || (b.kind === 'node' && RINGED.has(real))
          ? { stroke: LIGHT_BOX }
          : {}),
      x: b.x,
      y: b.y,
      // a place for a picture is paler than the node it belongs to
      ...((b.photo ? 0.5 : (REAL_ALPHA[b.kind] ?? nodeAlpha))
        ? { alpha: b.photo ? 0.5 : (REAL_ALPHA[b.kind] ?? nodeAlpha) }
        : {}),
      ...(b.rot ? { rot: { deg: b.rot, cx: b.cx / 2, cy: b.cy / 2 } } : {}),
    }))
  }
  const items = Array.from({ length: SA_ITEMS[layout] }, () => '')
  return layoutShapes(layout as SmartArtLayout, items, SA_CX, SA_CY).map((s) => ({
    d: shapePreviewPath(s.prst, s.box.cx, s.box.cy) ?? '',
    color: `#${s.color}`,
    x: s.box.x,
    y: s.box.y,
    alpha: s.alpha,
  }))
}

/** How a choice of Change Colors paints an item: CSS colours of the document's theme */
export interface PreviewSwatch {
  fill: string
  stroke: string
  opacity?: number
}

/** What a choice of SmartArt Styles lays on the shapes: the fields of a quick style it is drawn from */
export interface PreviewLook {
  line: number
  fill: number
  effect: number
  camera?: string
  light?: { rig: string }
  bevel?: { prst?: string }
  depth?: number
  material?: string
  z?: number
}

// the plane a camera shows the diagram on, as an affine map about the picture's middle
const CAMERA: Record<string, string> = {
  perspectiveRelaxedModerately: 'matrix(0.9 0 -0.16 0.66 0 0)',
  isometricOffAxis2Left: 'matrix(0.74 0.26 -0.3 0.62 0 0)',
  perspectiveAbove: 'matrix(0.92 0 0 0.5 0 0)',
}
const SHADE = '#000000'
const SHINE = '#FFFFFF'

/**
 * A diagram's own layout as one choice of Change Colors or of SmartArt Styles draws it: every
 * item in its colour of the choice, under the line, fill, bevel and scene of the style.
 */
export function SmartArtChoicePreview({
  layout,
  swatches,
  look,
  paper = '#FFFFFF',
  width = 40,
}: {
  layout: SmartArtChoice
  swatches: readonly PreviewSwatch[]
  look: PreviewLook
  /** the colour of the slide: what an outlined shape is filled with */
  paper?: string
  width?: number
}) {
  const uid = useId().replace(/[^a-zA-Z0-9]/g, '')
  const real = (REAL_DIAGRAM_LAYOUTS as Partial<Record<SmartArtChoice, DgmLayout>>)[layout]
  if (!real) return <SmartArtPreview layout={layout} width={width} />
  const boxes = dgmLayoutBoxes(real, SA_ITEMS[layout], SA_CX, SA_CY).filter(
    (b) => !(b.kind === 'detail' && BARE_TEXT.has(real)),
  )
  const unit = SA_CX / 120
  const scene = look.camera ? CAMERA[look.camera] : undefined
  // how far a shape with depth reaches down, and how far one that stands off the ground is from its shadow
  const deep = look.depth ? Math.max(2, Math.min(6, look.depth / 32000)) * unit : 0
  const lifted = look.z ? 3 * unit : look.effect >= 2 ? 1.5 * unit : look.effect ? unit : 0
  const sheen = look.fill === 3 ? 0.5 : look.fill === 2 ? 0.32 : 0
  const edge = look.bevel ? (look.bevel.prst === 'hardEdge' ? 0.55 : 0.4) : 0
  // a bevel that goes in is lit from the other corner; a powder takes the gloss off
  const sunk = look.bevel?.prst === 'relaxedInset' || look.bevel?.prst === 'divot'
  const matte = look.material === 'powder'
  const metal = look.material === 'metal'
  const warm = look.light?.rig === 'sunset'
  const shapes = boxes.map((b, i) => {
    const sw = swatches[(b.item ?? 0) % swatches.length] ?? swatches[0]!
    const outlined = sw.fill.toLowerCase() === paper.toLowerCase()
    const ink = outlined ? sw.stroke : sw.fill
    const d = ownPath(b) ?? shapePreviewPath(b.prst, b.cx, b.cy) ?? ''
    const at =
      `translate(${b.x} ${b.y})` + (b.rot ? ` rotate(${b.rot} ${b.cx / 2} ${b.cy / 2})` : '')
    if (b.kind === 'line')
      return <path key={i} d={d} transform={at} fill="none" stroke={ink} strokeWidth={unit} />
    const node = b.kind === 'node' && !b.photo
    const fill = b.kind === 'light' || (node && outlined) ? paper : node ? sw.fill : ink
    const alpha =
      (b.photo ? 0.5 : (REAL_ALPHA[b.kind] ?? (real === 'basicVenn' ? 0.5 : 1))) *
      (node ? (sw.opacity ?? 1) : 1)
    const stroke =
      b.kind === 'light' || (node && outlined)
        ? ink
        : look.line && (node || b.photo)
          ? sw.stroke
          : undefined
    const solid = b.kind !== 'detail'
    return (
      <g key={i} transform={at}>
        {solid && lifted > 0 && (
          <path
            d={d}
            transform={`translate(${lifted} ${lifted + deep})`}
            fill={SHADE}
            opacity={0.22}
          />
        )}
        {solid && deep > 0 && (
          <>
            <path
              d={d}
              transform={`translate(0 ${deep})`}
              fill={fill}
              stroke={fill}
              strokeWidth={unit / 2}
            />
            <path d={d} transform={`translate(0 ${deep})`} fill={SHADE} opacity={0.38} />
          </>
        )}
        <path
          d={d}
          fill={b.kind === 'detail' ? 'none' : fill}
          fillOpacity={alpha}
          stroke={stroke}
          strokeWidth={stroke ? (look.line === 3 ? 2.4 : 1) * unit : undefined}
        />
        {solid && sheen > 0 && <path d={d} fill={`url(#${uid}s)`} opacity={sheen} />}
        {solid && edge > 0 && (
          <path d={d} fill={`url(#${uid}${sunk ? 'i' : 'b'})`} opacity={edge} />
        )}
        {solid && matte && <path d={d} fill={SHINE} opacity={0.2} />}
        {solid && metal && <path d={d} fill={`url(#${uid}m)`} opacity={0.6} />}
        {solid && warm && <path d={d} fill={`url(#${uid}w)`} opacity={0.35} />}
      </g>
    )
  })
  return (
    <svg
      width={width}
      height={(width * SA_CY) / SA_CX}
      viewBox={`0 0 ${SA_CX} ${SA_CY}`}
      aria-hidden
    >
      <defs>
        <linearGradient id={`${uid}s`} x1="0" y1="0" x2="0" y2="1">
          <stop offset="0" stopColor={SHINE} stopOpacity="1" />
          <stop offset="1" stopColor={SHINE} stopOpacity="0" />
        </linearGradient>
        <linearGradient id={`${uid}b`} x1="0" y1="0" x2="1" y2="1">
          <stop offset="0" stopColor={SHINE} stopOpacity="1" />
          <stop offset="0.45" stopColor={SHINE} stopOpacity="0" />
          <stop offset="0.55" stopColor={SHADE} stopOpacity="0" />
          <stop offset="1" stopColor={SHADE} stopOpacity="0.8" />
        </linearGradient>
        <linearGradient id={`${uid}i`} x1="1" y1="1" x2="0" y2="0">
          <stop offset="0" stopColor={SHINE} stopOpacity="1" />
          <stop offset="0.45" stopColor={SHINE} stopOpacity="0" />
          <stop offset="0.55" stopColor={SHADE} stopOpacity="0" />
          <stop offset="1" stopColor={SHADE} stopOpacity="0.8" />
        </linearGradient>
        <linearGradient id={`${uid}m`} x1="0" y1="0" x2="0" y2="1">
          <stop offset="0" stopColor={SHADE} stopOpacity="0.4" />
          <stop offset="0.4" stopColor={SHINE} stopOpacity="1" />
          <stop offset="0.6" stopColor={SHINE} stopOpacity="0.2" />
          <stop offset="1" stopColor={SHADE} stopOpacity="0.5" />
        </linearGradient>
        <linearGradient id={`${uid}w`} x1="0" y1="0" x2="1" y2="1">
          <stop offset="0" stopColor="#FFB347" stopOpacity="1" />
          <stop offset="1" stopColor="#B03A2E" stopOpacity="0.6" />
        </linearGradient>
      </defs>
      <g
        data-scene={scene ? look.camera : undefined}
        transform={
          scene
            ? `translate(${SA_CX / 2} ${SA_CY / 2}) ${scene} translate(${-SA_CX / 2} ${-SA_CY / 2})`
            : undefined
        }
      >
        {shapes}
      </g>
    </svg>
  )
}

export function SmartArtPreview({
  layout,
  width = 44,
}: {
  layout: SmartArtChoice
  width?: number
}) {
  return (
    <svg
      width={width}
      height={(width * SA_CY) / SA_CX}
      viewBox={`0 0 ${SA_CX} ${SA_CY}`}
      aria-hidden
    >
      {smartArtPreviewShapes(layout).map((s, i) => (
        <path
          key={i}
          d={s.d}
          transform={
            `translate(${s.x} ${s.y})` +
            (s.rot ? ` rotate(${s.rot.deg} ${s.rot.cx} ${s.rot.cy})` : '')
          }
          fill={s.color}
          fillOpacity={s.alpha}
          stroke={s.stroke}
          strokeWidth={s.stroke ? SA_CX / 120 : undefined}
        />
      ))}
    </svg>
  )
}
