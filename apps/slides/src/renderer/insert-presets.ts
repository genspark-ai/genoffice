/**
 * Preset data for the Insert tab: shape gallery / icon gallery / WordArt / SmartArt / chart samples / built-in equations.
 * Display names go through i18n (lazy getters, follow language switches); prst/id/geometry data stay unchanged.
 */
import { SHAPE_GALLERY_GROUPS } from '@genoffice/ui'
import { t, type StringKey } from './i18n/locale'
import { orderShapeGroups } from './menu-orders'
import { ACTION_BUTTONS } from '../shared/action-buttons'
import type { SmartArtChoice } from '../../../../packages/pptx-engine/src/smartart-layout'

// ── Shape gallery ─────────────────────────────────────────────────────────────

export interface ShapeDef {
  /** OOXML prstGeom name (also drives the gallery preview, see ShapePreview) */
  prst: string
  label: string
}

const shape = (prst: string, key: StringKey): ShapeDef => ({
  prst,
  get label() {
    return t(key)
  },
})

const shapeGroup = (key: StringKey, shapes: ShapeDef[]): { group: string; shapes: ShapeDef[] } => ({
  get group() {
    return t(key)
  },
  shapes,
})

/** Built from the cross-app shared gallery so every app shows the same shapes. */
const shapeGallery = (
  groups: ReadonlyArray<(typeof SHAPE_GALLERY_GROUPS)[number]>,
): Array<{ group: string; shapes: ShapeDef[] }> => [
  ...groups.map((g) =>
    shapeGroup(
      g.groupKey as StringKey,
      g.shapes.map((sh) => shape(sh.prst, sh.labelKey as StringKey)),
    ),
  ),
  // PowerPoint only: the last group of its Shapes gallery
  shapeGroup(
    'ribbonActionButtons',
    ACTION_BUTTONS.map((b) => shape(b.prst, `ribbonActionBtn${b.name}`)),
  ),
]

export const SHAPE_GALLERY = shapeGallery(SHAPE_GALLERY_GROUPS)
/** The same shapes in the order of the toolbar's galleries */
export const TOOLBAR_SHAPE_GALLERY = shapeGallery(orderShapeGroups(SHAPE_GALLERY_GROUPS))

// ── Icon gallery (24px stroke style, rasterized then inserted as PNG images) ──────────────

export interface IconDef {
  name: string
  /** Inner markup of viewBox 0 0 24 24 (stroke=currentColor fill=none) */
  body: string
}

const I = (key: StringKey, body: string): IconDef => ({
  get name() {
    return t(key)
  },
  body,
})

export const ICON_GALLERY: IconDef[] = [
  I(
    'ribbonIconStar',
    '<path d="M12 3l2.7 5.6 6.1.8-4.5 4.2 1.1 6L12 16.8 6.6 19.6l1.1-6L3.2 9.4l6.1-.8z"/>',
  ),
  I(
    'ribbonIconHeart',
    '<path d="M12 20.5C6 15.5 3 12.3 3 8.9 3 6.2 5.1 4 7.7 4c1.7 0 3.3.9 4.3 2.4C13 4.9 14.6 4 16.3 4 18.9 4 21 6.2 21 8.9c0 3.4-3 6.6-9 11.6z"/>',
  ),
  I('ribbonIconCheck', '<path d="M4 12.5l5 5L20 6.5"/>'),
  I('ribbonIconCross', '<path d="M6 6l12 12M18 6L6 18"/>'),
  I('ribbonIconPlus', '<path d="M12 5v14M5 12h14"/>'),
  I(
    'ribbonIconWarning',
    '<path d="M12 3L2.5 20h19z"/><path d="M12 9.5v5"/><circle cx="12" cy="17.2" r="0.6"/>',
  ),
  I(
    'ribbonIconInfo',
    '<circle cx="12" cy="12" r="9"/><path d="M12 11v5"/><circle cx="12" cy="8" r="0.6"/>',
  ),
  I(
    'ribbonIconQuestion',
    '<circle cx="12" cy="12" r="9"/><path d="M9.5 9.3A2.6 2.6 0 0 1 12 7.5c1.4 0 2.5 1 2.5 2.3 0 1.6-2.1 2-2.5 3.4v.6"/><circle cx="12" cy="16.6" r="0.6"/>',
  ),
  I(
    'ribbonIconBulb',
    '<path d="M9 18h6M10 21h4"/><path d="M12 3a6 6 0 0 1 3.5 10.9c-.8.6-1 1.3-1 2.1h-5c0-.8-.2-1.5-1-2.1A6 6 0 0 1 12 3z"/>',
  ),
  I(
    'ribbonIconGear',
    '<circle cx="12" cy="12" r="3.2"/><path d="M12 2.5v3M12 18.5v3M2.5 12h3M18.5 12h3M5 5l2.1 2.1M16.9 16.9L19 19M19 5l-2.1 2.1M7.1 16.9L5 19"/>',
  ),
  I('ribbonIconClock', '<circle cx="12" cy="12" r="9"/><path d="M12 6.5V12l3.8 2.4"/>'),
  I(
    'ribbonIconCalendar',
    '<rect x="3.5" y="5" width="17" height="15.5" rx="2"/><path d="M3.5 9.5h17M8 3v4M16 3v4"/>',
  ),
  I(
    'ribbonIconMail',
    '<rect x="3" y="5.5" width="18" height="13" rx="2"/><path d="M3.5 7l8.5 6 8.5-6"/>',
  ),
  I(
    'ribbonIconPhone',
    '<path d="M5.5 4h3.6l1.4 4.2-2.1 1.6a12.5 12.5 0 0 0 5.8 5.8l1.6-2.1L20 14.9v3.6c0 .8-.7 1.5-1.5 1.5C10.5 20 4 13.5 4 5.5 4 4.7 4.7 4 5.5 4z"/>',
  ),
  I(
    'ribbonIconLocation',
    '<path d="M12 21.5S5 14.7 5 9.8A7 7 0 0 1 19 9.8c0 4.9-7 11.7-7 11.7z"/><circle cx="12" cy="9.8" r="2.6"/>',
  ),
  I('ribbonIconUser', '<circle cx="12" cy="8" r="4"/><path d="M4.5 20.5a7.5 7.5 0 0 1 15 0"/>'),
  I(
    'ribbonIconTeam',
    '<circle cx="8.5" cy="9" r="3.2"/><circle cx="16.5" cy="10" r="2.6"/><path d="M2.5 19.5a6 6 0 0 1 12 0M14.8 19.5a5 5 0 0 1 6.7-4.7"/>',
  ),
  I(
    'ribbonIconHouse',
    '<path d="M4 11.5L12 4l8 7.5"/><path d="M6 10v10h12V10"/><path d="M10 20v-5.5h4V20"/>',
  ),
  I(
    'ribbonIconDocument',
    '<path d="M6.5 3h7L18.5 8v13h-12z"/><path d="M13 3.5V8.5h5"/><path d="M9 12.5h6M9 15.5h6"/>',
  ),
  I(
    'ribbonIconFolder',
    '<path d="M3.5 6.5c0-1.1.9-2 2-2h4l2 2.5h7c1.1 0 2 .9 2 2v9c0 1.1-.9 2-2 2h-13c-1.1 0-2-.9-2-2z"/>',
  ),
  I(
    'ribbonIconCamera',
    '<rect x="3" y="7" width="18" height="13" rx="2"/><path d="M8.5 7L10 4.5h4L15.5 7"/><circle cx="12" cy="13.3" r="3.4"/>',
  ),
  I(
    'ribbonIconMusic',
    '<path d="M9 18.5V6l10-2v12.5"/><circle cx="6.8" cy="18.5" r="2.3"/><circle cx="16.8" cy="16.5" r="2.3"/>',
  ),
  I(
    'ribbonIconCloud',
    '<path d="M7 18.5a4.2 4.2 0 0 1-.6-8.4 5.6 5.6 0 0 1 10.9 1.2A3.7 3.7 0 0 1 17 18.5z"/>',
  ),
  I(
    'ribbonIconLock',
    '<rect x="5.5" y="10.5" width="13" height="10" rx="2"/><path d="M8.5 10.5V8a3.5 3.5 0 0 1 7 0v2.5"/><circle cx="12" cy="15.3" r="1.2"/>',
  ),
  I('ribbonIconSearch', '<circle cx="10.5" cy="10.5" r="6.5"/><path d="M15.5 15.5L21 21"/>'),
  I(
    'ribbonIconCart',
    '<circle cx="9.5" cy="19.5" r="1.4"/><circle cx="17.5" cy="19.5" r="1.4"/><path d="M3 4.5h2.5l2.4 10.5h10.2L20.5 8h-13"/>',
  ),
  I(
    'ribbonIconTrophy',
    '<path d="M8 4h8v5.5a4 4 0 0 1-8 0z"/><path d="M8 5.5H4.5a3.5 3.5 0 0 0 3.6 3.5M16 5.5h3.5a3.5 3.5 0 0 1-3.6 3.5"/><path d="M12 13.5v3M8.5 20.5h7M10 16.5h4l.8 4h-5.6z"/>',
  ),
  I(
    'ribbonIconRocket',
    '<path d="M12 2.5c3.5 2 5 5.5 5 9l-2.5 5h-5L7 11.5c0-3.5 1.5-7 5-9z"/><circle cx="12" cy="9" r="1.8"/><path d="M9.5 16.5L7 21M14.5 16.5L17 21M12 17v4.5"/>',
  ),
]

/** IconDef → complete SVG string (rasterization input). */
export function iconSvg(def: IconDef, color: string, size = 512): string {
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 24 24" ` +
    `fill="none" stroke="${color}" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">` +
    `${def.body}</svg>`
  )
}

export const ICON_COLORS = ['#404040', '#4472C4', '#ED7D31', '#70AD47', '#C00000', '#7030A0']

// WordArt presets are shared across apps — see @genoffice/ui wordart-presets.ts.

// ── SmartArt layouts ──────────────────────────────────────────────────

export interface SmartArtDef {
  layout: SmartArtChoice
  label: string
  defaultItems: string[]
}

const smartArt = (
  layout: SmartArtDef['layout'],
  key: StringKey,
  items: StringKey[],
): SmartArtDef => ({
  layout,
  get label() {
    return t(key)
  },
  get defaultItems() {
    return items.map((k) => t(k))
  },
})

const THREE_ITEMS: StringKey[] = [
  'ribbonSmartArtItem1',
  'ribbonSmartArtItem2',
  'ribbonSmartArtItem3',
]

// In the order of PowerPoint's categories (List, Process, Cycle, Hierarchy, Relationship,
// Matrix, Pyramid), each layout once, under the first category that has it.
export const SMARTART_GALLERY: SmartArtDef[] = [
  smartArt('list', 'ribbonSmartArtVerticalBulletList', THREE_ITEMS),
  smartArt('horizontalBulletList', 'ribbonSmartArtHorizontalBulletList', THREE_ITEMS),
  smartArt('bendingPictureAccentList', 'ribbonSmartArtBendingPictureAccentList', THREE_ITEMS),
  smartArt('continuousPictureList', 'ribbonSmartArtContinuousPictureList', THREE_ITEMS),
  smartArt('verticalPictureAccentList', 'ribbonSmartArtVerticalPictureAccentList', THREE_ITEMS),
  smartArt('verticalBlockList', 'ribbonSmartArtVerticalBlockList', THREE_ITEMS),
  smartArt('verticalChevronList', 'ribbonSmartArtVerticalChevronList', THREE_ITEMS),
  smartArt('pyramidList', 'ribbonSmartArtPyramidList', THREE_ITEMS),
  smartArt('targetList', 'ribbonSmartArtTargetList', THREE_ITEMS),
  smartArt('hierarchyList', 'ribbonSmartArtHierarchyList', THREE_ITEMS),
  smartArt('process', 'ribbonSmartArtProcess', [
    'ribbonSmartArtPlan',
    'ribbonSmartArtDo',
    'ribbonSmartArtCheck',
    'ribbonSmartArtAct',
  ]),
  smartArt('continuousBlockProcess', 'ribbonSmartArtContinuousBlockProcess', THREE_ITEMS),
  smartArt('basicTimeline', 'ribbonSmartArtBasicTimeline', THREE_ITEMS),
  smartArt('chevronList', 'ribbonSmartArtChevronList', THREE_ITEMS),
  smartArt('cycle', 'ribbonSmartArtCycle', [
    'ribbonSmartArtAnalyze',
    'ribbonSmartArtDesign',
    'ribbonSmartArtImplement',
    'ribbonSmartArtEvaluate',
  ]),
  smartArt('hierarchy', 'ribbonSmartArtHierarchy', [
    'ribbonSmartArtCeo',
    'ribbonSmartArtRnd',
    'ribbonSmartArtMarketing',
    'ribbonSmartArtOps',
  ]),
  smartArt('radialList', 'ribbonSmartArtRadialList', THREE_ITEMS),
  smartArt('basicTarget', 'ribbonSmartArtBasicTarget', THREE_ITEMS),
  smartArt('venn', 'ribbonSmartArtVenn', THREE_ITEMS),
  smartArt('matrix', 'ribbonSmartArtMatrix', [
    'ribbonSmartArtStrength',
    'ribbonSmartArtWeakness',
    'ribbonSmartArtOpportunity',
    'ribbonSmartArtThreat',
  ]),
  smartArt('pyramid', 'ribbonSmartArtPyramid', THREE_ITEMS),
]

// ── Chart sample data (default presets, editable after insertion) ────────────────

export interface ChartPresetDef {
  kind:
    | 'bar'
    | 'bar3D'
    | 'bar3DStacked'
    | 'bar3DPercentStacked'
    | 'bar3DStandard'
    | 'barH3D'
    | 'barH3DStacked'
    | 'barH3DPercentStacked'
    | 'line3D'
    | 'area3D'
    | 'area3DStacked'
    | 'area3DPercentStacked'
    | 'barStacked'
    | 'barPercentStacked'
    | 'barH'
    | 'barHStacked'
    | 'barHPercentStacked'
    | 'line'
    | 'lineStacked'
    | 'linePercentStacked'
    | 'area'
    | 'areaStacked'
    | 'areaPercentStacked'
    | 'pie'
    | 'pie3D'
    | 'doughnut'
    | 'scatter'
    | 'bubble'
    | 'bubble3D'
    | 'stockHLC'
    | 'stockOHLC'
    | 'surface3D'
    | 'surfaceWireframe3D'
    | 'contour'
    | 'contourWireframe'
    | 'radar'
    | 'comboBarLine'
    | 'lineNoMarkers'
    | 'lineStackedNoMarkers'
    | 'linePercentStackedNoMarkers'
    | 'lineMarkers'
    | 'lineStackedMarkers'
    | 'linePercentStackedMarkers'
    | 'scatterMarkers'
    | 'scatterSmoothMarkers'
    | 'scatterSmooth'
    | 'scatterStraightMarkers'
    | 'scatterStraight'
    | 'comboBarLinePrimary'
    | 'comboBarLineSecondary'
    | 'comboAreaColumn'
    | ChartexKind
  label: string
}

/** Kinds of the 2014 chart extension (PowerPoint's Treemap … Funnel entries) */
export type ChartexKind =
  'treemap' | 'sunburst' | 'histogram' | 'pareto' | 'boxWhisker' | 'waterfall' | 'funnel'

const CHARTEX_KINDS: ReadonlySet<string> = new Set<ChartexKind>([
  'treemap',
  'sunburst',
  'histogram',
  'pareto',
  'boxWhisker',
  'waterfall',
  'funnel',
])

export const isChartexKind = (kind: string | undefined): kind is ChartexKind =>
  kind != null && CHARTEX_KINDS.has(kind)

type ChartKind = ChartPresetDef['kind']

/**
 * PowerPoint's Insert > Chart: its categories, the sub-headings inside each, and under
 * them the kinds this app draws, by PowerPoint's names and in its order. Every list of
 * chart kinds (the ribbon gallery, Change Chart Type, the right-click menu) reads this.
 */
export const CHART_CATEGORIES: ReadonlyArray<{
  title: StringKey
  groups: ReadonlyArray<{
    title: StringKey
    kinds: ReadonlyArray<readonly [kind: ChartKind, label: StringKey]>
  }>
}> = [
  {
    title: 'ribbonChartKindBar',
    groups: [
      {
        title: 'ribbonChartSub2DColumn',
        kinds: [
          ['bar', 'ribbonChartGalleryBar'],
          ['barStacked', 'ribbonChartGalleryBarStacked'],
          ['barPercentStacked', 'ribbonChartKindBarPercentStacked'],
        ],
      },
      {
        title: 'ribbonChartSub3DColumn',
        kinds: [
          ['bar3D', 'ribbonChartKindBar3D'],
          ['bar3DStacked', 'ribbonChartKindBar3DStacked'],
          ['bar3DPercentStacked', 'ribbonChartKindBar3DPercentStacked'],
          ['bar3DStandard', 'ribbonChartSub3DColumn'],
        ],
      },
      {
        title: 'ribbonChartSub2DBar',
        kinds: [
          ['barH', 'ribbonChartKindBarHClustered'],
          ['barHStacked', 'ribbonChartKindBarHStacked'],
          ['barHPercentStacked', 'ribbonChartKindBarHPercentStacked'],
        ],
      },
      {
        title: 'ribbonChartSub3DBar',
        kinds: [
          ['barH3D', 'ribbonChartKindBarH3D'],
          ['barH3DStacked', 'ribbonChartKindBarH3DStacked'],
          ['barH3DPercentStacked', 'ribbonChartKindBarH3DPercentStacked'],
        ],
      },
    ],
  },
  {
    title: 'ribbonChartKindLine',
    groups: [
      {
        title: 'ribbonChartSub2DLine',
        kinds: [
          ['lineNoMarkers', 'ribbonChartKindLine'],
          ['lineStackedNoMarkers', 'ribbonChartKindLineStacked'],
          ['linePercentStackedNoMarkers', 'ribbonChartKindLinePercentStacked'],
          ['lineMarkers', 'ribbonChartKindLineMarkers'],
          ['lineStackedMarkers', 'ribbonChartKindLineStackedMarkers'],
          ['linePercentStackedMarkers', 'ribbonChartKindLinePercentStackedMarkers'],
        ],
      },
      { title: 'ribbonChartKindLine3D', kinds: [['line3D', 'ribbonChartKindLine3D']] },
      {
        title: 'ribbonChartSub2DArea',
        kinds: [
          ['area', 'ribbonChartKindArea'],
          ['areaStacked', 'ribbonChartKindAreaStacked'],
          ['areaPercentStacked', 'ribbonChartKindAreaPercentStacked'],
        ],
      },
      {
        title: 'ribbonChartKindArea3D',
        kinds: [
          ['area3D', 'ribbonChartKindArea3D'],
          ['area3DStacked', 'ribbonChartKindArea3DStacked'],
          ['area3DPercentStacked', 'ribbonChartKindArea3DPercentStacked'],
        ],
      },
    ],
  },
  {
    title: 'ribbonChartKindPie',
    groups: [
      { title: 'ribbonChartSub2DPie', kinds: [['pie', 'ribbonChartKindPie']] },
      { title: 'ribbonChartKindPie3D', kinds: [['pie3D', 'ribbonChartKindPie3D']] },
      { title: 'ribbonChartGalleryDoughnut', kinds: [['doughnut', 'ribbonChartGalleryDoughnut']] },
    ],
  },
  {
    title: 'ribbonChartCatHierarchy',
    groups: [
      { title: 'ribbonChartKindTreemap', kinds: [['treemap', 'ribbonChartKindTreemap']] },
      { title: 'ribbonChartKindSunburst', kinds: [['sunburst', 'ribbonChartKindSunburst']] },
    ],
  },
  {
    title: 'ribbonChartCatStatistical',
    groups: [
      {
        title: 'ribbonChartKindHistogram',
        kinds: [
          ['histogram', 'ribbonChartKindHistogram'],
          ['pareto', 'ribbonChartKindPareto'],
        ],
      },
      { title: 'ribbonChartKindBoxWhisker', kinds: [['boxWhisker', 'ribbonChartKindBoxWhisker']] },
    ],
  },
  {
    title: 'ribbonChartCatScatter',
    groups: [
      {
        title: 'ribbonChartKindScatter',
        kinds: [
          ['scatterMarkers', 'ribbonChartKindScatter'],
          ['scatterSmoothMarkers', 'ribbonChartKindScatterSmoothMarkers'],
          ['scatterSmooth', 'ribbonChartKindScatterSmooth'],
          ['scatterStraightMarkers', 'ribbonChartKindScatterLinesMarkers'],
          ['scatterStraight', 'ribbonChartKindScatterStraight'],
        ],
      },
      {
        title: 'ribbonChartKindBubble',
        kinds: [
          ['bubble', 'ribbonChartKindBubble'],
          ['bubble3D', 'ribbonChartKindBubble3D'],
        ],
      },
    ],
  },
  {
    title: 'ribbonChartKindWaterfall',
    groups: [
      { title: 'ribbonChartKindWaterfall', kinds: [['waterfall', 'ribbonChartKindWaterfall']] },
      { title: 'ribbonChartKindFunnel', kinds: [['funnel', 'ribbonChartKindFunnel']] },
      {
        title: 'ribbonChartSubStock',
        kinds: [
          ['stockHLC', 'ribbonChartKindStockHLC'],
          ['stockOHLC', 'ribbonChartKindStockOHLC'],
        ],
      },
      {
        title: 'ribbonChartSubSurface',
        kinds: [
          ['surface3D', 'ribbonChartKindSurface3D'],
          ['surfaceWireframe3D', 'ribbonChartKindSurfaceWireframe3D'],
          ['contour', 'ribbonChartKindContour'],
          ['contourWireframe', 'ribbonChartKindContourWireframe'],
        ],
      },
      { title: 'ribbonChartKindRadar', kinds: [['radar', 'ribbonChartKindRadar']] },
    ],
  },
  {
    title: 'ribbonChartCatCombo',
    groups: [
      {
        title: 'ribbonChartCatCombo',
        kinds: [
          ['comboBarLinePrimary', 'ribbonChartKindComboPrimary'],
          ['comboBarLineSecondary', 'ribbonChartKindComboSecondary'],
          ['comboAreaColumn', 'ribbonChartKindComboAreaColumn'],
        ],
      },
    ],
  },
]

/**
 * What PowerPoint gives a chart inserted from its ribbon, for the kinds aligned so far: a
 * title, major value gridlines, and for bars their spacing. Its title is automatic: the
 * series name on a pie, "Chart Title" otherwise. Other kinds are inserted bare, as before.
 */
export function chartInsertDefaults(
  kind: ChartPresetDef['kind'],
  data: { series: Array<{ name: string }> },
  chartTitle: string,
): {
  title?: string
  gridlines?: boolean
  gapWidthPct?: number
  overlapPct?: number
  catAxisTickOut?: boolean
} {
  if (kind === 'bar')
    return { title: chartTitle, gridlines: true, gapWidthPct: 219, overlapPct: -27 }
  if (kind === 'barH') return { title: chartTitle, gridlines: true, gapWidthPct: 182 }
  if (kind === 'lineNoMarkers') return { title: chartTitle, gridlines: true }
  // the value gridlines of a 3-D chart run over its walls
  if (/^(bar|barH|line|area)3D/.test(kind)) return { title: chartTitle, gridlines: true }
  if (kind === 'pie') return { title: data.series[0]?.name || chartTitle }
  // a new area chart has tick marks on its category axis
  if (kind === 'area' || kind === 'areaStacked')
    return { title: chartTitle, gridlines: true, catAxisTickOut: true }
  return {}
}

/** Every chart kind with its name, in gallery order */
export const CHART_KIND_LABELS: ReadonlyArray<readonly [kind: ChartKind, label: StringKey]> =
  CHART_CATEGORIES.flatMap((category) => category.groups.flatMap((group) => group.kinds))

export const CHART_GALLERY: ChartPresetDef[] = CHART_KIND_LABELS.map(([kind, key]) => ({
  kind,
  get label() {
    return t(key)
  },
}))

export function chartSampleData(kind: ChartPresetDef['kind']): {
  categories: string[]
  series: Array<{ name: string; values: number[] }>
} {
  const quarters = ['ribbonSampleQ1', 'ribbonSampleQ2', 'ribbonSampleQ3', 'ribbonSampleQ4'] as const
  if (kind === 'pie' || kind === 'pie3D' || kind === 'doughnut') {
    return {
      categories: quarters.map((k) => t(k)),
      series: [{ name: t('ribbonSampleSales'), values: [8.2, 3.2, 1.4, 1.2] }],
    }
  }
  if (kind.startsWith('scatter')) {
    // PowerPoint's sample; the categories are the X values (the engine writes c:xVal)
    return {
      categories: ['0.7', '1.8', '2.6'],
      series: [{ name: t('ribbonSampleYValues'), values: [2.7, 3.2, 0.8] }],
    }
  }
  if (kind === 'bubble' || kind === 'bubble3D') {
    // PowerPoint's sample: an X column, then the Y values and the size of each bubble
    return {
      categories: ['0.7', '1.8', '2.6'],
      series: [
        { name: t('ribbonSampleYValues'), values: [2.7, 3.2, 0.8] },
        { name: t('paneSizeSection'), values: [10, 4, 8] },
      ],
    }
  }
  if (kind === 'stockHLC' || kind === 'stockOHLC') {
    // PowerPoint's sample of each kind: the two do not share their prices
    const [open, high, low, close] =
      kind === 'stockOHLC'
        ? [
            [44, 25, 38, 50, 34],
            [55, 57, 57, 58, 36],
            [11, 12, 13, 11, 5],
            [25, 38, 50, 34, 18],
          ]
        : [[], [55, 57, 57, 58, 58], [11, 12, 13, 11, 35], [32, 35, 34, 35, 43]]
    const hlc = [
      { name: t('ribbonSampleHigh'), values: high! },
      { name: t('ribbonSampleLow'), values: low! },
      { name: t('ribbonSampleClose'), values: close! },
    ]
    return {
      categories: ['1/5/2002', '1/6/2002', '1/7/2002', '1/8/2002', '1/9/2002'],
      series: kind === 'stockOHLC' ? [{ name: t('ribbonSampleOpen'), values: open! }, ...hlc] : hlc,
    }
  }
  if (kind === 'area3D' || kind === 'area3DStacked' || kind === 'area3DPercentStacked') {
    // PowerPoint's sample for a 3-D area: five dates, two series
    return {
      categories: ['1/5/2002', '1/6/2002', '1/7/2002', '1/8/2002', '1/9/2002'],
      series: [
        { name: t('ribbonSampleSeriesN', { n: 1 }), values: [32, 32, 28, 12, 15] },
        { name: t('ribbonSampleSeriesN', { n: 2 }), values: [12, 12, 12, 21, 28] },
      ],
    }
  }
  if (kind === 'comboBarLine') {
    // Combo chart: first two series as columns (sales/cost), last series as a line (growth rate, on the secondary axis)
    return {
      categories: quarters.map((k) => t(k)),
      series: [
        { name: t('ribbonSampleSales'), values: [4.3, 2.5, 3.5, 4.5] },
        { name: t('ribbonSampleCost'), values: [2.4, 1.8, 2.6, 2.8] },
        { name: t('ribbonSampleGrowth'), values: [2.0, 1.2, 2.6, 3.4] },
      ],
    }
  }
  const categoryN = (count: number) =>
    Array.from({ length: count }, (_, i) => t('ribbonSampleCategoryN', { n: i + 1 }))
  const one = (values: number[]) => [{ name: t('ribbonSampleSeriesN', { n: 1 }), values }]
  if (kind === 'waterfall')
    return { categories: categoryN(5), series: one([4.3, 2.5, -1.8, 3.5, -2]) }
  if (kind === 'funnel') return { categories: categoryN(5), series: one([50, 40, 30, 20, 10]) }
  if (kind === 'treemap' || kind === 'sunburst')
    return { categories: categoryN(6), series: one([8, 6, 5, 4, 3, 2]) }
  if (kind === 'pareto') return { categories: categoryN(5), series: one([4.3, 2.5, 3.5, 4.5, 1.2]) }
  if (kind === 'histogram') {
    // observations, one per row: the chart counts them into bins
    const values = [2, 3, 3, 4, 4, 4, 5, 5, 5, 5, 6, 6, 6, 7, 7, 8, 9, 11]
    return { categories: values.map((_, i) => String(i + 1)), series: one(values) }
  }
  if (kind === 'boxWhisker') {
    // PowerPoint's sample: three series of 22 observations, each row under its category
    const names = categoryN(3)
    const rows = [9, 7, 6].flatMap((count, i) => Array.from({ length: count }, () => names[i]!))
    const observed = [
      [
        -7, -10, -28, 47, 11, -24, -24, 36, 10, -78, 47, -24, -17, -12, -11, 17, 14, 46, -18, 19,
        -26, -20,
      ],
      [-3, 1, -6, 10, 34, 128, 22, -12, -28, 6, 31, 3, 12, -12, -13, 6, 15, 41, 16, 10, 23, 16],
      [-24, 11, 34, -19, 4, 27, 27, -3, 44, 50, 91, -8, 36, 16, 24, 46, 14, -6, 48, 23, 23, -18],
    ]
    return {
      categories: rows,
      series: observed.map((values, i) => ({
        name: t('ribbonSampleSeriesN', { n: i + 1 }),
        values,
      })),
    }
  }
  if (kind === 'radar') {
    return {
      categories: [
        t('ribbonSampleComm'),
        t('ribbonSampleCollab'),
        t('ribbonSampleExecution'),
        t('ribbonSampleInnovation'),
        t('ribbonSampleLeadership'),
      ],
      series: [
        { name: t('ribbonSampleSeriesN', { n: 1 }), values: [3.5, 4.2, 3.0, 4.5, 3.8] },
        { name: t('ribbonSampleSeriesN', { n: 2 }), values: [4.4, 2.5, 4.0, 2.8, 3.2] },
      ],
    }
  }
  return {
    categories: [1, 2, 3, 4].map((n) => t('ribbonSampleCategoryN', { n })),
    series: [
      { name: t('ribbonSampleSeriesN', { n: 1 }), values: [4.3, 2.5, 3.5, 4.5] },
      { name: t('ribbonSampleSeriesN', { n: 2 }), values: [2.4, 4.4, 1.8, 2.8] },
      { name: t('ribbonSampleSeriesN', { n: 3 }), values: [2, 2, 3, 5] },
    ],
  }
}

/** Insert > Equation: PowerPoint's built-in equations, in its order, as LaTeX. */
export interface EquationDef {
  key: StringKey
  label: string
  latex: string
}

const eq = (key: StringKey, latex: string): EquationDef => ({
  key,
  latex,
  get label() {
    return t(key)
  },
})

export const EQUATION_GALLERY: EquationDef[] = [
  eq('ribbonEqCircleArea', 'A=\\pi r^2'),
  eq('ribbonEqBinomial', '(x+a)^n=\\sum_{k=0}^{n}\\binom{n}{k}x^k a^{n-k}'),
  eq('ribbonEqExpansionSum', '(1+x)^n=1+\\frac{nx}{1!}+\\frac{n(n-1)x^2}{2!}+\\cdots'),
  eq(
    'ribbonEqFourier',
    'f(x)=a_0+\\sum_{n=1}^{\\infty}\\left(a_n\\cos\\frac{n\\pi x}{L}+b_n\\sin\\frac{n\\pi x}{L}\\right)',
  ),
  eq('ribbonEqPythagorean', 'a^2+b^2=c^2'),
  eq('ribbonEqQuadratic', 'x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}'),
  eq(
    'ribbonEqTaylor',
    'e^x=1+\\frac{x}{1!}+\\frac{x^2}{2!}+\\frac{x^3}{3!}+\\cdots,\\quad -\\infty<x<\\infty',
  ),
  eq(
    'ribbonEqTrig1',
    '\\sin\\alpha\\pm\\sin\\beta=2\\sin\\frac{1}{2}(\\alpha\\pm\\beta)\\cos\\frac{1}{2}(\\alpha\\mp\\beta)',
  ),
  eq(
    'ribbonEqTrig2',
    '\\cos\\alpha+\\cos\\beta=2\\cos\\frac{1}{2}(\\alpha+\\beta)\\cos\\frac{1}{2}(\\alpha-\\beta)',
  ),
]

/**
 * Home > Convert to SmartArt: the layouts of PowerPoint's gallery this app can
 * build, under PowerPoint's names and in its order. A layout it lacks (Basic
 * Pyramid) is still inserted from Insert > SmartArt and by the command itself.
 */
export const CONVERT_SMARTART: ReadonlyArray<{ layout: SmartArtChoice; key: StringKey }> = [
  { layout: 'list', key: 'ribbonSmartArtVerticalBulletList' },
  { layout: 'verticalBlockList', key: 'ribbonSmartArtVerticalBlockList' },
  { layout: 'verticalPictureAccentList', key: 'ribbonSmartArtVerticalPictureAccentList' },
  { layout: 'targetList', key: 'ribbonSmartArtTargetList' },
  { layout: 'horizontalBulletList', key: 'ribbonSmartArtHorizontalBulletList' },
  { layout: 'hierarchy', key: 'ribbonSmartArtHierarchy' },
  { layout: 'hierarchyList', key: 'ribbonSmartArtHierarchyList' },
  { layout: 'continuousPictureList', key: 'ribbonSmartArtContinuousPictureList' },
  { layout: 'radialList', key: 'ribbonSmartArtRadialList' },
  { layout: 'cycle', key: 'ribbonSmartArtCycle' },
  { layout: 'verticalChevronList', key: 'ribbonSmartArtVerticalChevronList' },
  { layout: 'chevronList', key: 'ribbonSmartArtChevronList' },
  { layout: 'continuousBlockProcess', key: 'ribbonSmartArtContinuousBlockProcess' },
  { layout: 'basicTimeline', key: 'ribbonSmartArtBasicTimeline' },
  { layout: 'process', key: 'ribbonSmartArtProcess' },
  { layout: 'bendingPictureAccentList', key: 'ribbonSmartArtBendingPictureAccentList' },
  { layout: 'pyramidList', key: 'ribbonSmartArtPyramidList' },
  { layout: 'matrix', key: 'ribbonSmartArtMatrix' },
  { layout: 'venn', key: 'ribbonSmartArtVenn' },
  { layout: 'basicTarget', key: 'ribbonSmartArtBasicTarget' },
]
