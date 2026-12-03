import type { ChartStyleInfo } from '@genoffice/pptx-render'

type LabelSpec = NonNullable<ChartStyleInfo['dataLabelSpec']>

export interface QuickLayout {
  /** PowerPoint's number for the layout in its Quick Layout gallery */
  n: number
  title: boolean
  legendPos: ChartStyleInfo['legendPos']
  /** Which marks are labelled, with what and where; null for none */
  labels: LabelSpec | null
  catAxisTitle: boolean
  valAxisTitle: boolean
  gridlines: boolean
  minorGridlines: boolean
  dataTable: boolean
  valAxisHidden: boolean
  catAxisHidden: boolean
  catAxisLineHidden: boolean
  valAxisTickOut: boolean
  catAxisTickOut: boolean
  dropLines: boolean
  hiLowLines: boolean
  /** Bars only; an overlap PowerPoint removes is 0 */
  gapWidthPct?: number
  overlapPct?: number
  /** Gridlines standing on the category axis: the X axis of an X Y chart */
  catGridlines?: boolean
  catMinorGridlines?: boolean
  /** A doughnut's hole, where the layout sets it */
  holeSizePct?: number
  /** What the layout also sets that no chart here can be given yet */
  also?: ReadonlyArray<'trendline' | 'seriesAxis' | 'gapDepth'>
}

/** The kinds PowerPoint's galleries were measured on; each has a gallery of its own */
export type QuickLayoutFamily =
  | 'column'
  | 'bar'
  | 'line'
  | 'pie'
  | 'doughnut'
  | 'area'
  | 'scatter'
  | 'radar'
  | 'stock'
  | 'combo'
  | 'column3D'
  | 'surface'

const VALUES: LabelSpec = { on: 'all', value: true }
const NAME_ON_LAST_POINT: LabelSpec = { on: 'lastPoint', value: true, seriesName: true }
const LAST_SERIES_IN_END: LabelSpec = { on: 'lastSeries', value: true, pos: 'inEnd' }

// a new chart of any kind: a title, the legend at the bottom, major gridlines
const FRESH = {
  title: true,
  legendPos: 'b',
  labels: null,
  catAxisTitle: false,
  valAxisTitle: false,
  gridlines: true,
  minorGridlines: false,
  dataTable: false,
  valAxisHidden: false,
  catAxisHidden: false,
  catAxisLineHidden: false,
  valAxisTickOut: false,
  catAxisTickOut: false,
  dropLines: false,
  hiLowLines: false,
} as const satisfies Omit<QuickLayout, 'n'>

const bothTitles = { catAxisTitle: true, valAxisTitle: true }
const noAxis = { valAxisHidden: true, gridlines: false }
const gap = (gapWidthPct: number, overlapPct = 0) => ({ gapWidthPct, overlapPct })

const COLUMN: QuickLayout[] = [
  { ...FRESH, n: 1, legendPos: 'r', ...gap(150) },
  { ...FRESH, n: 2, legendPos: 't', labels: VALUES, ...noAxis, ...gap(150, -25) },
  { ...FRESH, n: 3, ...gap(75, -25) },
  { ...FRESH, n: 4, title: false, labels: VALUES, gridlines: false, ...gap(75) },
  { ...FRESH, n: 5, legendPos: 'none', valAxisTitle: true, dataTable: true, ...gap(150) },
  {
    ...FRESH,
    n: 6,
    legendPos: 'none',
    labels: NAME_ON_LAST_POINT,
    valAxisTitle: true,
    ...gap(150),
  },
  {
    ...FRESH,
    n: 7,
    title: false,
    legendPos: 'r',
    ...bothTitles,
    minorGridlines: true,
    valAxisTickOut: true,
    ...gap(300),
  },
  {
    ...FRESH,
    n: 8,
    legendPos: 'none',
    ...bothTitles,
    gridlines: false,
    valAxisTickOut: true,
    ...gap(0),
  },
  { ...FRESH, n: 9, legendPos: 'r', ...bothTitles, valAxisTickOut: true, ...gap(150) },
  { ...FRESH, n: 10, legendPos: 'r', labels: LAST_SERIES_IN_END, ...gap(75, 40) },
  {
    ...FRESH,
    n: 11,
    title: false,
    legendPos: 'r',
    valAxisTickOut: true,
    catAxisTickOut: true,
    ...gap(150),
  },
]

// a clustered bar chart has no layout like the column chart's 8, and no value axis title in 5
const BAR: QuickLayout[] = [
  ...COLUMN.slice(0, 4),
  { ...COLUMN[4]!, valAxisTitle: false },
  COLUMN[5]!,
  COLUMN[6]!,
  { ...COLUMN[8]!, n: 8 },
  { ...COLUMN[9]!, n: 9 },
  { ...COLUMN[10]!, n: 10 },
]

const LINE: QuickLayout[] = [
  { ...FRESH, n: 1, legendPos: 'r', valAxisTitle: true },
  { ...FRESH, n: 2, legendPos: 't', labels: VALUES, ...noAxis },
  { ...FRESH, n: 3 },
  { ...FRESH, n: 4, title: false, gridlines: false },
  { ...FRESH, n: 5, legendPos: 'none', valAxisTitle: true, dataTable: true },
  {
    ...FRESH,
    n: 6,
    legendPos: 'none',
    labels: { ...NAME_ON_LAST_POINT, pos: 'r' },
    valAxisTitle: true,
  },
  {
    ...FRESH,
    n: 7,
    title: false,
    legendPos: 'r',
    ...bothTitles,
    dropLines: true,
    valAxisTickOut: true,
  },
  { ...FRESH, n: 8, labels: { ...VALUES, pos: 'ctr' }, ...noAxis, catAxisLineHidden: true },
  { ...FRESH, n: 9, legendPos: 'r', labels: VALUES },
  { ...FRESH, n: 10, legendPos: 'r', ...bothTitles, hiLowLines: true, valAxisTickOut: true },
  { ...FRESH, n: 11, title: false, legendPos: 'none', ...noAxis, catAxisHidden: true },
  { ...FRESH, n: 12, title: false, legendPos: 'r', valAxisTickOut: true, catAxisTickOut: true },
]

const pie = (
  n: number,
  title: boolean,
  legendPos: QuickLayout['legendPos'],
  labels: Omit<LabelSpec, 'on'> | null,
): QuickLayout => ({
  ...FRESH,
  gridlines: false,
  n,
  title,
  legendPos,
  labels: labels && { on: 'all', ...labels },
})
const PIE: QuickLayout[] = [
  pie(1, true, 'none', { categoryName: true, percent: true }),
  pie(2, true, 't', { percent: true }),
  pie(3, false, 'b', null),
  pie(4, false, 'none', { value: true, categoryName: true }),
  pie(5, true, 'none', { categoryName: true }),
  pie(6, true, 'r', { percent: true }),
  pie(7, false, 'r', null),
]

// a doughnut has the pie's layouts; the six that have a title or labels also set its hole
const DOUGHNUT: QuickLayout[] = PIE.map((l) => (l.n === 7 ? l : { ...l, holeSizePct: 50 }))

const ticksBoth = { valAxisTickOut: true, catAxisTickOut: true }

const AREA: QuickLayout[] = [
  { ...FRESH, n: 1, legendPos: 'r', valAxisTitle: true },
  { ...FRESH, n: 2, legendPos: 't' },
  { ...FRESH, n: 3 },
  { ...FRESH, n: 4, title: false, labels: VALUES, gridlines: false },
  { ...FRESH, n: 5, legendPos: 'none', dataTable: true },
  { ...FRESH, n: 6, legendPos: 'r', ...bothTitles, minorGridlines: true },
  { ...FRESH, n: 7, legendPos: 'r', dropLines: true },
  { ...FRESH, n: 8, title: false, legendPos: 'r', ...ticksBoth },
]

// an X Y chart: `gridlines` are the Y axis's, `catGridlines` the X axis's
const X_NAMED: LabelSpec = { on: 'all', value: true, categoryName: true }
const xy = { ...FRESH, gridlines: false }
const SCATTER: QuickLayout[] = [
  { ...xy, n: 1, legendPos: 'r', ...bothTitles, gridlines: true },
  { ...xy, n: 2, legendPos: 't', labels: X_NAMED, valAxisHidden: true },
  {
    ...xy,
    n: 3,
    title: false,
    legendPos: 'r',
    ...bothTitles,
    gridlines: true,
    minorGridlines: true,
    catGridlines: true,
    catMinorGridlines: true,
    ...ticksBoth,
    also: ['trendline'],
  },
  { ...xy, n: 4, title: false },
  {
    ...xy,
    n: 5,
    legendPos: 'r',
    labels: { ...X_NAMED, pos: 'r' },
    ...bothTitles,
    gridlines: true,
    ...ticksBoth,
  },
  {
    ...xy,
    n: 6,
    legendPos: 'r',
    labels: { on: 'lastPoint', value: true, categoryName: true, pos: 'r' },
    ...bothTitles,
    gridlines: true,
  },
  {
    ...xy,
    n: 7,
    legendPos: 'r',
    labels: { ...X_NAMED, pos: 'r' },
    gridlines: true,
    catGridlines: true,
    ...ticksBoth,
  },
  { ...xy, n: 8, gridlines: true, catGridlines: true },
  {
    ...xy,
    n: 9,
    legendPos: 'r',
    ...bothTitles,
    gridlines: true,
    minorGridlines: true,
    ...ticksBoth,
    also: ['trendline'],
  },
  {
    ...xy,
    n: 10,
    title: false,
    legendPos: 'r',
    ...bothTitles,
    gridlines: true,
    minorGridlines: true,
    catGridlines: true,
    catMinorGridlines: true,
    ...ticksBoth,
  },
  { ...xy, n: 11, title: false, legendPos: 'r', gridlines: true, ...ticksBoth },
]

// every radar layout draws the category axis without its line
const radar = { ...FRESH, catAxisLineHidden: true }
const RADAR: QuickLayout[] = [
  { ...radar, n: 1, legendPos: 'r' },
  { ...radar, n: 2, legendPos: 't', labels: VALUES },
  { ...radar, n: 3, legendPos: 't', labels: VALUES, minorGridlines: true },
  { ...radar, n: 4, title: false, legendPos: 'r', valAxisTickOut: true },
]

const STOCK: QuickLayout[] = [
  { ...FRESH, n: 1, legendPos: 'none' },
  {
    ...FRESH,
    n: 2,
    title: false,
    legendPos: 'none',
    labels: { ...VALUES, pos: 'r' },
    gridlines: false,
  },
  { ...FRESH, n: 3, legendPos: 'none', catAxisLineHidden: true },
  { ...FRESH, n: 4, legendPos: 'none', dataTable: true },
  { ...FRESH, n: 5, title: false, legendPos: 'none', ...bothTitles, minorGridlines: true },
  {
    ...FRESH,
    n: 6,
    legendPos: 'none',
    labels: { on: 'lastPoint', value: true, pos: 'r' },
    ...bothTitles,
  },
  { ...FRESH, n: 7, title: false, legendPos: 'r', ...ticksBoth },
]

// a column and line combo has the column chart's layouts; in 10 the labelled last series
// is the line, which has no "inside end"
const COMBO: QuickLayout[] = COLUMN.map((l) =>
  l.n === 10 ? { ...l, labels: { on: 'lastSeries', value: true } } : l,
)

// a 3-D column chart has no overlap, and no layout like the column chart's 10
const COLUMN_3D: QuickLayout[] = [
  ...COLUMN.slice(0, 7).map((l) => ({ ...l, overlapPct: 0 })),
  { ...COLUMN[7]!, also: ['gapDepth'] },
  COLUMN[8]!,
  { ...COLUMN[10]!, n: 10 },
]

// every surface layout sets the series axis as well
const surface = { ...FRESH, also: ['seriesAxis'] as const }
const SURFACE: QuickLayout[] = [
  { ...surface, n: 1, legendPos: 'r', ...bothTitles },
  { ...surface, n: 2, legendPos: 't', ...noAxis },
  { ...surface, n: 3, legendPos: 't', catAxisLineHidden: true },
  { ...surface, n: 4, legendPos: 'r', catGridlines: true },
  { ...surface, n: 5, title: false, legendPos: 'r', ...ticksBoth },
]

const TABLES: Record<QuickLayoutFamily, QuickLayout[]> = {
  column: COLUMN,
  bar: BAR,
  line: LINE,
  pie: PIE,
  doughnut: DOUGHNUT,
  area: AREA,
  scatter: SCATTER,
  radar: RADAR,
  stock: STOCK,
  combo: COMBO,
  column3D: COLUMN_3D,
  surface: SURFACE,
}

type ChartKindInfo = Pick<ChartStyleInfo, 'kind' | 'presetKind'>

/**
 * The gallery a chart takes its layouts from, by what the chart actually is: a stock chart
 * is read as a line chart and a combo as a column chart, and neither is one. Sub-kinds that
 * were not measured take their measured sibling's gallery: a 3-D pie the pie's, the other
 * stock kinds the High-Low-Close chart's, every combo the column and line combo's.
 */
export function quickLayoutFamily(info: ChartKindInfo | null): QuickLayoutFamily {
  if (!info) return 'column'
  const preset = info.presetKind ?? ''
  if (preset.startsWith('stock')) return 'stock'
  if (preset.startsWith('combo') || info.kind === 'comboBarLine') return 'combo'
  switch (info.kind) {
    case 'pie':
    case 'pie3D':
      return 'pie'
    case 'doughnut':
      return 'doughnut'
    case 'line':
      return 'line'
    case 'area':
      return 'area'
    case 'scatter':
      return 'scatter'
    case 'radar':
      return 'radar'
    case 'bar3D':
      return 'column3D'
    case 'surface':
      return 'surface'
    default:
      return preset.startsWith('barH') ? 'bar' : 'column'
  }
}

/** Something a layout sets on a chart, beyond a legend, which every kind has */
type Part =
  | 'title'
  | 'labelsAll'
  | 'labelsLastSeries'
  | 'labelsLastPoint'
  | 'labelNames'
  | 'labelsInEnd'
  | 'labelsCentred'
  | 'labelsRight'
  | 'catAxisTitle'
  | 'valAxisTitle'
  | 'gridlines'
  | 'minorGridlines'
  | 'catGridlines'
  | 'catMinorGridlines'
  | 'holeSize'
  | 'trendline'
  | 'seriesAxis'
  | 'gapDepth'
  | 'dataTable'
  | 'valAxisHidden'
  | 'catAxisHidden'
  | 'catAxisLineHidden'
  | 'valAxisTickOut'
  | 'catAxisTickOut'
  | 'dropLines'
  | 'hiLowLines'
  | 'barSpacing'
  | 'overlap'
  | 'ownOverlap'

const LABELS = ['labelsAll', 'labelsLastSeries', 'labelsLastPoint', 'labelNames'] as const
const AXES = [
  'catAxisTitle',
  'valAxisTitle',
  'gridlines',
  'minorGridlines',
  'dataTable',
  'valAxisHidden',
  'catAxisHidden',
  'catAxisLineHidden',
  'valAxisTickOut',
  'catAxisTickOut',
] as const
const AXIS_TITLES_AND_GRID = [
  'catAxisTitle',
  'valAxisTitle',
  'gridlines',
  'minorGridlines',
] as const

/**
 * What a chart of a kind can be given: the parts that are both written into its file and
 * drawn. A stock chart is a stock chart here, not the line chart it is parsed as.
 */
function chartParts(info: ChartKindInfo | null): ReadonlySet<Part> {
  const of = (...parts: Part[]) => new Set<Part>(['title', ...parts])
  switch (quickLayoutFamily(info)) {
    case 'column':
      // stacked bars overlap fully, whatever a layout says
      return info?.kind === 'barStacked'
        ? of(...LABELS, 'labelsInEnd', ...AXES, 'barSpacing', 'ownOverlap')
        : of(...LABELS, 'labelsInEnd', ...AXES, 'barSpacing', 'overlap')
    case 'bar':
      return info?.kind === 'barStacked'
        ? of(...LABELS, 'labelsInEnd', ...AXES, 'barSpacing', 'ownOverlap')
        : of(...LABELS, 'labelsInEnd', ...AXES, 'barSpacing', 'overlap')
    case 'line':
      return of(...LABELS, 'labelsCentred', 'labelsRight', ...AXES, 'dropLines', 'hiLowLines')
    case 'area':
      return of(...LABELS, ...AXES, 'dropLines')
    case 'pie':
      return of('labelsAll', 'labelNames')
    case 'doughnut':
      return of('labelsAll', 'labelNames', 'holeSize')
    case 'scatter':
      return of(
        ...LABELS,
        'labelsRight',
        ...AXIS_TITLES_AND_GRID,
        'catGridlines',
        'catMinorGridlines',
        'valAxisHidden',
        'valAxisTickOut',
        'catAxisTickOut',
      )
    case 'stock':
      return of(...LABELS, 'labelsRight', ...AXES)
    case 'combo':
      return of(...LABELS, ...AXES, 'barSpacing', 'overlap')
    // the 3-D stage draws neither labels nor axis titles
    case 'column3D':
      return of('gridlines', 'minorGridlines', 'barSpacing')
    // a radar's spokes and a surface's floor are not axes a layout can dress here
    default:
      return of('gridlines', 'minorGridlines')
  }
}

/** The parts a layout needs of a chart; bar spacing only where the chart has bars */
function layoutParts(layout: QuickLayout, has: ReadonlySet<Part>): Part[] {
  const l = layout.labels
  const position = { inEnd: 'labelsInEnd', ctr: 'labelsCentred', r: 'labelsRight' } as const
  const on = {
    all: 'labelsAll',
    lastSeries: 'labelsLastSeries',
    lastPoint: 'labelsLastPoint',
  } as const
  const parts: Array<Part | false | undefined | null> = [
    layout.title && 'title',
    l && on[l.on],
    l && (l.seriesName || l.categoryName || l.percent) && 'labelNames',
    l?.pos && position[l.pos],
    ...AXES.map((key) => layout[key] && key),
    layout.catGridlines && 'catGridlines',
    layout.catMinorGridlines && 'catMinorGridlines',
    layout.holeSizePct != null && 'holeSize',
    ...(layout.also ?? []),
    layout.dropLines && 'dropLines',
    layout.hiLowLines && 'hiLowLines',
    has.has('barSpacing') && !has.has('ownOverlap') && !!layout.overlapPct && 'overlap',
  ]
  return parts.filter((part): part is Part => !!part)
}

/**
 * The layouts a chart is offered: those of its family that set nothing the chart's kind
 * cannot be given, so that a layout is never applied in part. The four measured kinds are
 * offered every layout of theirs.
 */
export function quickLayoutsFor(info: ChartKindInfo | null): QuickLayout[] {
  const has = chartParts(info)
  return TABLES[quickLayoutFamily(info)].filter((layout) =>
    layoutParts(layout, has).every((part) => has.has(part)),
  )
}

/** The chart edit a layout stands for: text the chart already has is kept, a missing one gets the placeholder */
export function quickLayoutOp(
  layout: QuickLayout,
  current: Pick<ChartStyleInfo, 'title' | 'autoTitle' | 'catAxisTitle' | 'valAxisTitle'> | null,
  placeholder: { title: string; axisTitle: string },
) {
  const { n: _n, also: _also, title, labels, catAxisTitle, valAxisTitle, ...parts } = layout
  return {
    catGridlines: false,
    catMinorGridlines: false,
    ...parts,
    title: title ? current?.title || current?.autoTitle || placeholder.title : '',
    catAxisTitle: catAxisTitle ? current?.catAxisTitle || placeholder.axisTitle : '',
    valAxisTitle: valAxisTitle ? current?.valAxisTitle || placeholder.axisTitle : '',
    dataLabels: !!labels,
    // the plain values of every series need no spec, and a spec left behind would outlive them
    ...(labels && !isPlainValues(labels) ? { dataLabelSpec: labels } : {}),
  }
}

const isPlainValues = (spec: LabelSpec): boolean => labelKey(spec, true) === labelKey(VALUES, true)

/** A label spec as one comparable string; a position only where the chart's kind keeps one */
function labelKey(spec: LabelSpec | undefined, withPos: boolean): string {
  const s = spec ?? VALUES
  const said = [s.value && 'value', s.seriesName && 'series', s.categoryName && 'category']
  return [s.on, ...said, s.percent && 'percent', withPos && s.pos].filter(Boolean).join(' ')
}

/**
 * Whether a chart is in a layout, by the parts its kind can be given: what it cannot carry
 * is not held against it.
 */
export function quickLayoutActive(layout: QuickLayout, current: ChartStyleInfo | null): boolean {
  if (!current) return false
  const has = chartParts(current)
  const position = has.has('labelsInEnd') || has.has('labelsCentred') || has.has('labelsRight')
  const labels =
    current.dataLabels === !!layout.labels &&
    (!layout.labels ||
      labelKey(current.dataLabelSpec, position) === labelKey(layout.labels, position))
  if (!!current.title !== layout.title || current.legendPos !== layout.legendPos || !labels)
    return false
  const same = (part: Part, now: unknown, wanted: unknown) => !has.has(part) || now === wanted
  return (
    AXES.every((key) => same(key, !!current[key], layout[key])) &&
    same('catGridlines', !!current.catGridlines, !!layout.catGridlines) &&
    same('catMinorGridlines', !!current.catMinorGridlines, !!layout.catMinorGridlines) &&
    (layout.holeSizePct == null || same('holeSize', current.holeSizePct, layout.holeSizePct)) &&
    same('dropLines', !!current.dropLines, layout.dropLines) &&
    same('hiLowLines', !!current.hiLowLines, layout.hiLowLines) &&
    same('barSpacing', current.gapWidthPct ?? 150, layout.gapWidthPct ?? 150) &&
    same('overlap', current.overlapPct ?? 0, layout.overlapPct ?? 0)
  )
}
