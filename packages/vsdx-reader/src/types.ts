export type VisioShapeKind =
  | 'rectangle'
  | 'roundedRectangle'
  | 'ellipse'
  | 'diamond'
  | 'terminator'
  | 'parallelogram'
  | 'document'
  | 'cylinder'
  | 'hexagon'
  | 'triangle'
  | 'cloud'
  | 'swimlane'
  | 'container'
  | 'text'
  | 'image'
  | 'group'
  | 'unknown'

export type VisioDash = 'none' | 'solid' | 'dash' | 'dot' | 'dashDot'
export type VisioRouting = 'straight' | 'rightAngle' | 'curved'

/** A line jump's shape, as Visio draws it: an arc, a gap, a square, or a two-sided peak. */
export type VisioJumpStyle = 'arc' | 'gap' | 'square' | 'sharp'

/**
 * A page's line jumps: every connector hops the lines it crosses in one style, either over those
 * drawn below it or, set to an axis, with its runs along that axis over the lines across them.
 */
export interface VisioJump {
  style: VisioJumpStyle
  on?: 'horizontal' | 'vertical'
}
export type VisioTextAlign = 'left' | 'center' | 'right' | 'justify'
export type VisioTextVertical = 'top' | 'middle' | 'bottom'

export interface VisioPoint {
  x: number
  y: number
}

/** The unrotated box in page px, origin top-left; flips then `rotation` apply about its centre. */
export interface VisioBox {
  x: number
  y: number
  width: number
  height: number
}

export interface VisioGradientStop {
  /** 0 to 1 along the gradient */
  offset: number
  color: string
}

export type VisioGradient =
  | {
      kind: 'linear'
      /** the way the stops run, in degrees clockwise from left-to-right */
      angle: number
      stops: VisioGradientStop[]
    }
  | {
      kind: 'radial'
      /** where the first stop is, on the unit box of the shape */
      cx: number
      cy: number
      stops: VisioGradientStop[]
    }

export interface VisioFill {
  /** null when the shape has no fill */
  color: string | null
  /** the cell was a theme value, so `color` is a best guess */
  themed: boolean
  /** below 1 when the fill lets what is under it show, 0 when none of it shows; absent when solid */
  opacity?: number
  gradient?: VisioGradient
}

export type VisioArrowHead =
  | 'open'
  | 'triangle'
  | 'oval'
  | 'diamond'
  | 'hollowTriangle'
  | 'hollowDiamond'
  // how many of the thing at that end take part, as an entity-relationship line marks it
  | 'one'
  | 'onlyOne'
  | 'many'
  | 'zeroOrOne'
  | 'oneOrMany'
  | 'zeroOrMany'

export interface VisioLine {
  /** null when the shape has no outline */
  color: string | null
  themed: boolean
  weight: number
  dash: VisioDash
  /** raw Visio LinePattern index */
  pattern: number
}

export interface VisioTextStyle {
  /** the family named on the shape itself; absent where a style, the theme or a face table sets it */
  font?: string
  size: number
  bold: boolean
  italic: boolean
  underline?: boolean
  color: string
  colorThemed: boolean
  align: VisioTextAlign
  vertical: VisioTextVertical
}

/** A stretch of a shape's text lettered one way. */
export interface VisioTextRun {
  text: string
  size: number
  bold: boolean
  italic: boolean
  underline?: boolean
  color: string
}

/** `M x y`, `L x y`, `C x1 y1 x2 y2 x y` or `Z`, in page px. */
export type VisioSegment = ['M' | 'L', number, number] | ['C', ...number[]] | ['Z']

/** One outline of a shape as drawn on the page, rotation and flips applied. */
export interface VisioPath {
  segments: VisioSegment[]
  filled: boolean
  stroked: boolean
}

export interface VisioImage {
  bytes: Uint8Array
  mime: string
  /** the part of the picture the shape shows, as shares of it from its top left */
  crop?: { left: number; top: number; width: number; height: number }
}

export interface VisioShape {
  id: string
  name: string
  /** NameU of the master this shape is an instance of; null for sub-shapes and plain shapes */
  masterName: string | null
  kind: VisioShapeKind
  parentId: string | null
  box: VisioBox
  /** degrees clockwise, 0 to 360 */
  rotation: number
  flipX: boolean
  flipY: boolean
  text: string
  textStyle: VisioTextStyle
  /** the text piece by piece, only when its pieces differ in size, weight, slant or colour */
  textRuns?: VisioTextRun[]
  /** the unrotated block the text is laid out in, in page px */
  textBox: VisioBox
  /** degrees clockwise the lines of text run at on the page; as `rotation` when absent */
  textRotation?: number
  fill: VisioFill
  line: VisioLine
  paths: VisioPath[]
  /** corner radius in px */
  rounding: number
  container: { header: string } | null
  visible: boolean
  layers: string[]
  image: VisioImage | null
  /** place in the page's drawing order, shapes and connectors counted together; later is on top */
  order?: number
}

export interface VisioConnector {
  id: string
  name: string
  masterName: string | null
  parentId: string | null
  begin: VisioPoint
  end: VisioPoint
  /** the whole path, begin and end included */
  points: VisioPoint[]
  beginShapeId: string | null
  endShapeId: string | null
  routing: VisioRouting
  /** its own line jumps over the page's: never, or always in one style; absent when it hops as the page says */
  jump?: VisioJumpStyle | 'never'
  beginArrow: boolean
  endArrow: boolean
  /** the head each arrow end is drawn with; absent on an end without one */
  beginHead?: VisioArrowHead
  endHead?: VisioArrowHead
  line: VisioLine
  text: string
  textStyle: VisioTextStyle
  visible: boolean
  layers: string[]
  /** place in the page's drawing order, shapes and connectors counted together; later is on top */
  order?: number
}

export interface VisioPage {
  id: string
  name: string
  width: number
  height: number
  shapes: VisioShape[]
  connectors: VisioConnector[]
  /** id of an entry in `VisioDocument.backgrounds` */
  backgroundPageId: string | null
  /** how the page's connectors hop the lines they cross; absent when they cross them flat */
  lineJumps?: VisioJump
}

export type VsdxWarningCode =
  | 'pages-truncated'
  | 'shapes-truncated'
  | 'depth-truncated'
  | 'text-truncated'
  | 'image-skipped'
  | 'page-unreadable'
  | 'master-unreadable'
  | 'duplicate-shape-id'

export interface VsdxWarning {
  code: VsdxWarningCode
  message: string
  page?: string
}

export interface VisioDocument {
  pages: VisioPage[]
  backgrounds: VisioPage[]
  warnings: VsdxWarning[]
}

export interface VsdxLimits {
  maxPages: number
  maxShapesPerPage: number
  maxDepth: number
  maxTextLength: number
  maxConnectorPoints: number
  maxImageBytes: number
  maxTotalImageBytes: number
  maxXmlBytes: number
  maxZipParts: number
  maxZipPartBytes: number
  maxZipTotalBytes: number
}

export interface ReadVsdxOptions {
  limits?: Partial<VsdxLimits>
}

export const DEFAULT_VSDX_LIMITS: VsdxLimits = {
  maxPages: 200,
  maxShapesPerPage: 5000,
  maxDepth: 32,
  maxTextLength: 20000,
  maxConnectorPoints: 500,
  maxImageBytes: 16 * 1024 * 1024,
  maxTotalImageBytes: 128 * 1024 * 1024,
  maxXmlBytes: 32 * 1024 * 1024,
  maxZipParts: 5000,
  maxZipPartBytes: 64 * 1024 * 1024,
  maxZipTotalBytes: 512 * 1024 * 1024,
}
