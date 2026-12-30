/** The order of the ribbon's dropdown rows, apart from what each row draws and runs. */
import type { ShapeGalleryGroup } from '@genoffice/ui'

/** Shape groups of the ribbon's gallery, by the shared gallery's group keys */
const SHAPE_GROUP_ORDER = [
  'ribbonShapeGroupRects',
  'ribbonShapeGroupBasic',
  'ribbonShapeGroupLines',
  'ribbonShapeGroupArrows',
  'ribbonShapeGroupCallouts',
  'ribbonShapeGroupFlowchart',
  'ribbonShapeGroupStars',
] as const

const SHAPE_ORDER = (
  'ellipse triangle rtTriangle parallelogram trapezoid diamond pentagon hexagon octagon pie chord ' +
  'teardrop frame halfFrame corner diagStripe plus plaque can cube bevel arc leftBracket ' +
  'rightBracket leftBrace rightBrace foldedCorner mathPlus donut noSmoking blockArc smileyFace ' +
  'heart lightningBolt sun moon cloud ' +
  'homePlate chevron ' +
  'flowChartProcess flowChartAlternateProcess flowChartDecision flowChartPredefinedProcess ' +
  'flowChartInternalStorage flowChartDocument flowChartMultidocument flowChartTerminator ' +
  'flowChartPreparation flowChartManualInput flowChartManualOperation flowChartConnector ' +
  'flowChartOffpageConnector flowChartPunchedTape flowChartSummingJunction flowChartOr ' +
  'flowChartCollate flowChartSort flowChartExtract flowChartMerge flowChartDelay ' +
  'flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay ' +
  'irregularSeal1 irregularSeal2 star4 star5 star6 star7 star8 star10 star12 star16 star24 star32 ' +
  'ribbon2 ribbon wave doubleWave'
).split(' ')

/** Sorts by a list; what the list does not name keeps its place before the named ones */
const byList = <T>(items: readonly T[], list: readonly string[], key: (item: T) => string): T[] =>
  [...items].sort((a, b) => list.indexOf(key(a)) - list.indexOf(key(b)))

export const orderShapeGroups = (groups: readonly ShapeGalleryGroup[]): ShapeGalleryGroup[] =>
  byList(groups, SHAPE_GROUP_ORDER, (g) => g.groupKey).map((g) => ({
    ...g,
    shapes: byList(g.shapes, SHAPE_ORDER, (s) => s.prst),
  }))

export const SLIDE_SIZE_ORDER = ['4:3', '16:9', 'A4', 'A3'] as const

/** Shape Outline ▸ dashes, as OOXML prstDash names */
export const OUTLINE_DASH_ORDER = ['solid', 'sysDot', 'dash', 'dashDot'] as const
export type OutlineDash = (typeof OUTLINE_DASH_ORDER)[number]

export const GRADIENT_DIR_ORDER = ['diag', 'down', 'right', 'radial'] as const

export const TEXTURE_ORDER = [
  'paper',
  'canvas',
  'denim',
  'marble',
  'granite',
  'parchment',
  'cork',
  'wood',
] as const
export type FillTexture = (typeof TEXTURE_ORDER)[number]
