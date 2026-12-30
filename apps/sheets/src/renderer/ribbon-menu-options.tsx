import { SHAPE_GALLERY_GROUPS, type ShapeGalleryGroup } from '@genoffice/ui'
import type { ChartSeriesVisualState } from '@genoffice/xlsx-gateway/domain/chart-visual'
import type { PageMarginsSetting } from '@genoffice/xlsx-gateway/shared/edit-schemas'

import { CHART_PALETTES, chartLayoutPresets } from './app-constants'
import type { StringKey, t as translate } from './i18n/locale'
import { MenuIcon, type MenuIconName } from './menu-glyphs'
import {
  CellStylePreview,
  ChartPreview,
  ColorStrip,
  FontPairPreview,
  LayoutPreview,
  schemeSwatches,
  SparklinePreview,
  TableStylePreview,
  ThemePreview,
} from './menu-previews'
import { PASTE_SPECIAL_OPEN_SHELL_COMMAND } from './paste-special'
import { MARGIN_PRESETS, type PrintMargins } from './print-settings'
import type { MenuOption } from './RibbonMenuDrop'
import { COLOR_SCHEMES, FONT_SCHEMES, THEME_PRESETS } from './themes'

/**
 * What the ribbon's dropdown menus list: the entries in their order, the
 * dividers between blocks, each entry's glyph or preview, and which entry is
 * the current one. ExcelShell.tsx places the menus and runs what is picked.
 */

type Translate = typeof translate

const item = (
  value: string,
  label: string,
  icon: MenuIconName,
  extra: Partial<MenuOption> = {},
): MenuOption => ({ value, label, icon: <MenuIcon name={icon} />, ...extra })
const SEP = { sep: true } as const

// ---- Home ----

export const pasteOptions = (t: Translate): MenuOption[] => [
  item('paste-special:value', t('appPasteValuesOnly'), 'pasteValues'),
  item('paste-special:formula', t('appPasteFormulasOnly'), 'pasteFormulas'),
  item('paste-special:format', t('appPasteFormattingOnly'), 'pasteFormats'),
  item('paste-special:col-width', t('appPasteColWidths'), 'pasteWidths'),
  item('paste-special:besides-border', t('appPasteExceptBorders'), 'pasteNoBorders'),
  item(PASTE_SPECIAL_OPEN_SHELL_COMMAND, t('appPasteSpecialDialog'), 'pasteDialog', SEP),
]

export const borderOptions = (t: Translate): MenuOption[] => [
  item('bottom', t('appBorderBottom'), 'borderBottom', { head: t('appBorders') }),
  item('top', t('appBorderTop'), 'borderTop'),
  item('left', t('appBorderLeft'), 'borderLeft'),
  item('right', t('appBorderRight'), 'borderRight'),
  item('none', t('appBorderNone'), 'borderNone', SEP),
  item('all', t('appBorderAll'), 'borderAll'),
  item('outer', t('appBorderOuter'), 'borderOuter'),
  item('thick-outer', t('appBorderThickOuter'), 'borderThickOuter'),
]

export const rotationOptions = (t: Translate): MenuOption[] => [
  item('45', t('appAngleCcw'), 'angleCcw'),
  item('-45', t('appAngleCw'), 'angleCw'),
  item('vertical', t('appVerticalText'), 'directionStacked'),
  item('90', t('appRotateUp'), 'textUp'),
  item('-90', t('appRotateDown'), 'textDown'),
  item('0', t('appClearRotation'), 'textLevel'),
]

const ROTATION_CHOICE: Record<number, string> = {
  45: '45',
  135: '-45',
  255: 'vertical',
  90: '90',
  180: '-90',
}
/** the entry for a cell's textRotation; '' for level text or an angle not listed */
export const rotationChoice = (textRotation: number | null | undefined): string =>
  (textRotation != null && ROTATION_CHOICE[textRotation]) || ''

export const mergeOptions = (t: Translate): MenuOption[] => [
  item('merge:center', t('appMergeCenter'), 'mergeCenter'),
  item('merge:across', t('appMergeAcross'), 'mergeAcross'),
  item('merge:cells', t('appMergeCells'), 'mergeBlock'),
  item('merge:unmerge', t('appUnmergeCells'), 'unmerge'),
]

export const tableStyleOptions = (t: Translate): MenuOption[] =>
  (
    [
      ['TableStyleLight1', 'appTableStyleLight1', 'appTableStyleFamilyLight'],
      ['TableStyleLight9', 'appTableStyleLight9'],
      ['TableStyleMedium2', 'appTableStyleMedium2', 'appTableStyleFamilyMedium'],
      ['TableStyleMedium3', 'appTableStyleMedium3'],
      ['TableStyleMedium7', 'appTableStyleMedium7'],
      ['TableStyleDark2', 'appTableStyleDark2', 'appTableStyleFamilyDark'],
    ] as const
  ).map(([style, label, head]) => ({
    value: `format-as-table:${style}`,
    label: t(label),
    icon: <TableStylePreview name={style} />,
    ...(head ? { head: t(head) } : {}),
  }))

const CELL_STYLE_BLOCKS: readonly (readonly (readonly [string, StringKey])[])[] = [
  [
    ['bad', 'appStyleBad'],
    ['good', 'appStyleGood'],
    ['neutral', 'appStyleNeutral'],
  ],
  [
    ['calculation', 'appStyleCalculation'],
    ['input', 'appStyleInput'],
    ['output', 'appStyleOutput'],
    ['warning-text', 'appStyleWarningText'],
  ],
  [
    ['heading-1', 'appStyleHeading1'],
    ['heading-2', 'appStyleHeading2'],
    ['title', 'appTitle'],
    ['total', 'appStyleTotal'],
  ],
  [
    ['accent1-20', 'appStyleAccent120'],
    ['accent1-40', 'appStyleAccent140'],
    ['accent1', 'appStyleAccent1'],
  ],
]
export const cellStyleOptions = (t: Translate): MenuOption[] =>
  CELL_STYLE_BLOCKS.flatMap((block, blockIndex) =>
    block.map(([style, label], index) => ({
      value: `cell-style:${style}`,
      label: t(label),
      icon: <CellStylePreview name={style} label={t(label)} />,
      ...(blockIndex > 0 && index === 0 ? SEP : {}),
    })),
  )

export const insertOptions = (t: Translate): MenuOption[] => [
  item('insert-cells', t('appInsertCells'), 'cellInsert'),
  item('insert-row-here', t('appInsertRow'), 'rowInsert', SEP),
  item('insert-col-here', t('appInsertCol'), 'columnInsert'),
]

export const deleteOptions = (t: Translate): MenuOption[] => [
  item('delete-cells', t('appDeleteCells'), 'cellDelete'),
  item('delete-row-here', t('appDeleteRow'), 'rowDelete', SEP),
  item('delete-col-here', t('appDeleteCol'), 'columnDelete'),
]

export const formatOptions = (t: Translate): MenuOption[] => [
  item('row-height-open', `${t('appRowHeight')}…`, 'rowHeight'),
  item('autofit-row-height', t('appAutoFitRowHeight'), 'rowAutofit'),
  item('col-width-open', `${t('appColWidth')}…`, 'columnWidth', SEP),
  item('autofit-col-width', t('appAutoFitColWidth'), 'columnAutofit'),
  item('format-cells', `${t('appFormatCells')}…`, 'cellFormat', SEP),
]

export const fillOptions = (t: Translate): MenuOption[] => [
  item('fill-down', t('appFillDown'), 'fillDown'),
  item('fill-right', t('appFillRight'), 'fillRight'),
  item('fill-up', t('appFillUp'), 'fillUp'),
  item('fill-left', t('appFillLeft'), 'fillLeft'),
  item('fill-series-open', t('appFillSeries'), 'fillSeries'),
  item('flash-fill', t('appFlashFill'), 'fillFlash'),
]

export const clearOptions = (t: Translate): MenuOption[] => [
  item('all', t('appClearAll'), 'clear'),
  item('formats', t('appClearFormats'), 'clearFormat'),
  item('contents', t('appClearContents'), 'clearContents'),
  item('comments', t('appClearComments'), 'clearComments'),
  item('hyperlinks', t('appClearHyperlinks'), 'clearLinks'),
]

export const sortFilterOptions = (t: Translate): MenuOption[] => [
  item('sort:asc', t('appSortAToZ'), 'sortAscending'),
  item('sort:desc', t('appSortZToA'), 'sortDescending'),
  item('sort-custom-open', t('appCustomSort'), 'sortCustom'),
  item('filter-toggle', t('appFilter'), 'filter', SEP),
  item('filter-clear', t('appClearFilterTitle'), 'filterClear'),
  item('filter-reapply', t('appReapplyTitle'), 'filterReapply'),
]

export const findOptions = (t: Translate): MenuOption[] => [
  item('find', `${t('appFind')}…`, 'search'),
  item('replace', `${t('appReplace')}…`, 'replace'),
  item('goto-open', `${t('appGoTo')}…`, 'goTo'),
]

// ---- Insert ----

/** one category's chart types: tiles with a sample, or a plain row for a lone type */
export const chartTypeOptions = (
  t: Translate,
  types: readonly {
    readonly id: string
    readonly label: StringKey
    readonly icon: MenuIconName
  }[],
): MenuOption[] =>
  types.map(({ id, label, icon }) => ({
    value: `insert-chart:${id}`,
    label: t('appChartGridTitle', { type: t(label) }),
    icon: types.length > 1 ? <ChartPreview type={id} /> : <MenuIcon name={icon} />,
  }))

export const pivotChartOptions = (t: Translate): MenuOption[] =>
  (
    [
      ['column', 'appChartColumn'],
      ['bar', 'appChartBar'],
      ['line', 'appChartLine'],
      ['pie', 'appChartPie'],
      ['doughnut', 'appChartDoughnut'],
      ['radar', 'appChartRadar'],
    ] as const
  ).map(([type, label]) => ({
    value: `insert-pivot-chart:${type}`,
    label: t(label),
    icon: <ChartPreview type={type} />,
  }))

export const sparklineOptions = (t: Translate): MenuOption[] =>
  (
    [
      ['line', 'appSparkLine'],
      ['column', 'appSparkColumn'],
      ['stacked', 'appSparkWinLoss'],
    ] as const
  ).map(([type, label]) => ({
    value: `sparkline:${type}`,
    label: t(label),
    icon: <SparklinePreview type={type} />,
  }))

/** the gallery's groups in order, and the shapes of the groups whose own order differs */
const SHAPE_GROUP_ORDER: readonly (readonly [string, string?])[] = [
  ['ribbonShapeGroupRects'],
  [
    'ribbonShapeGroupBasic',
    'ellipse triangle rtTriangle parallelogram trapezoid diamond pentagon hexagon octagon pie chord teardrop frame halfFrame corner diagStripe plus plaque can cube bevel arc leftBracket rightBracket leftBrace rightBrace foldedCorner mathPlus donut noSmoking blockArc smileyFace heart lightningBolt sun moon cloud',
  ],
  [
    'ribbonShapeGroupArrows',
    'rightArrow leftArrow upArrow downArrow leftRightArrow upDownArrow quadArrow bentArrow uturnArrow curvedRightArrow stripedRightArrow notchedRightArrow homePlate chevron',
  ],
  ['ribbonShapeGroupCallouts'],
  [
    'ribbonShapeGroupFlowchart',
    'flowChartProcess flowChartAlternateProcess flowChartDecision flowChartPredefinedProcess flowChartInternalStorage flowChartDocument flowChartMultidocument flowChartTerminator flowChartPreparation flowChartManualInput flowChartManualOperation flowChartConnector flowChartOffpageConnector flowChartPunchedTape flowChartSummingJunction flowChartOr flowChartCollate flowChartSort flowChartExtract flowChartMerge flowChartDelay flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay',
  ],
  [
    'ribbonShapeGroupStars',
    'irregularSeal1 irregularSeal2 star4 star5 star6 star7 star8 star10 star12 star16 star24 star32 ribbon2 ribbon wave doubleWave',
  ],
]

/** `list` in the order of `ids`; anything `ids` does not name keeps to the end */
function inOrder<T>(list: readonly T[], ids: readonly string[], idOf: (entry: T) => string): T[] {
  const rank = (entry: T): number => {
    const at = ids.indexOf(idOf(entry))
    return at < 0 ? ids.length : at
  }
  return [...list].sort((a, b) => rank(a) - rank(b))
}

/** The shared gallery without Lines: the grid draws shapes as filled paths, so no connectors. */
export const SHEET_SHAPE_GROUPS: readonly ShapeGalleryGroup[] = inOrder(
  SHAPE_GALLERY_GROUPS.filter((group) => group.groupKey !== 'ribbonShapeGroupLines'),
  SHAPE_GROUP_ORDER.map(([key]) => key),
  (group) => group.groupKey,
).map((group) => {
  const order = SHAPE_GROUP_ORDER.find(([key]) => key === group.groupKey)?.[1]
  return order
    ? { ...group, shapes: inOrder(group.shapes, order.split(' '), (shape) => shape.prst) }
    : group
})

// ---- Page Layout ----

export const themeOptions = (): MenuOption[] =>
  THEME_PRESETS.map((theme) => ({
    value: `page-layout:theme:${theme.id}`,
    label: theme.name,
    icon: <ThemePreview theme={theme} />,
  }))

export const themeColorOptions = (): MenuOption[] =>
  COLOR_SCHEMES.map((scheme) => ({
    value: `page-layout:theme-colors:${scheme.id}`,
    label: scheme.name,
    icon: <ColorStrip colors={schemeSwatches(scheme)} />,
  }))

export const themeFontOptions = (): MenuOption[] =>
  FONT_SCHEMES.map((fonts) => ({
    value: `page-layout:theme-fonts:${fonts.id}`,
    label: fonts.name,
    icon: <FontPairPreview fonts={fonts} />,
  }))

export const marginOptions = (t: Translate): MenuOption[] => [
  item('page-layout:margins:normal', t('appMarginNormal'), 'marginNormal'),
  item('page-layout:margins:wide', t('appMarginWide'), 'marginWide'),
  item('page-layout:margins:narrow', t('appMarginNarrow'), 'marginNarrow'),
  item('page-layout:margins:custom', t('appMarginCustomOpen'), 'marginCustom', SEP),
]

/** the margins entry in force: a preset by name or by its measures, else Custom */
export function marginChoice(
  setting: PageMarginsSetting | undefined,
  effective: PrintMargins,
): string {
  const same = (preset: PrintMargins): boolean =>
    (Object.keys(preset) as (keyof PrintMargins)[]).every(
      (edge) => Math.abs(preset[edge] - effective[edge]) < 0.005,
    )
  const name =
    typeof setting === 'string'
      ? setting
      : ((['normal', 'wide', 'narrow'] as const).find((key) => same(MARGIN_PRESETS[key])) ??
        'custom')
  return `page-layout:margins:${name}`
}

export const orientationOptions = (t: Translate): MenuOption[] => [
  item('page-layout:orientation:portrait', t('appPortrait'), 'pagePortrait'),
  item('page-layout:orientation:landscape', t('appLandscape'), 'pageLandscape'),
]

export const paperOptions = (): MenuOption[] => [
  item('page-layout:paper:1', 'Letter', 'paperLetter'),
  item('page-layout:paper:3', 'Tabloid', 'paperTabloid'),
  item('page-layout:paper:5', 'Legal', 'paperLegal'),
  item('page-layout:paper:7', 'Executive', 'paperExecutive'),
  item('page-layout:paper:8', 'A3', 'paperIso'),
  item('page-layout:paper:9', 'A4', 'paperIso'),
  item('page-layout:paper:11', 'A5', 'paperIso'),
]

export const printAreaOptions = (t: Translate): MenuOption[] => [
  item('page-layout:print-area:set', t('appSetPrintArea'), 'printAreaSet'),
  item('page-layout:print-area:clear', t('appClearPrintArea'), 'printAreaClear'),
]

export const breakOptions = (t: Translate): MenuOption[] => [
  item('page-layout:breaks:insert', t('appInsertPageBreak'), 'breakPage'),
  item('page-layout:breaks:remove', t('appRemovePageBreak'), 'breakRemove'),
  item('page-layout:breaks:reset', t('appResetAllPageBreaks'), 'breakReset', SEP),
]

export const printTitleOptions = (t: Translate): MenuOption[] => [
  item('page-layout:print-titles:first-row', t('appRepeatRow1'), 'rowTop'),
  item('page-layout:print-titles:selection', t('appRepeatSelectedRows'), 'rowPicked'),
  item('page-layout:print-titles:clear', t('appClearPrintTitles'), 'rowTopClear'),
]

// ---- Formulas, Data, Review, View ----

export const createNamesOptions = (t: Translate): MenuOption[] => [
  item('create-names:top', t('appCreateNamesTopRow'), 'rowTop'),
  item('create-names:left', t('appCreateNamesLeftCol'), 'columnLeft'),
]

export const textToColumnsOptions = (t: Translate): MenuOption[] => [
  item('text-to-columns:2', t('appSplitByComma'), 'splitComma'),
  item('text-to-columns:4', t('appSplitBySemicolon'), 'splitSemicolon'),
  item('text-to-columns:8', t('appSplitBySpace'), 'splitSpace'),
  item('text-to-columns:1', t('appSplitByTab'), 'splitTab'),
]

export const whatIfOptions = (t: Translate): MenuOption[] => [
  item('goal-seek-open', t('appGoalSeek'), 'goalSeek'),
  item('data-table-open', t('appDataTable'), 'dataTable'),
]

export const groupOptions = (
  t: Translate,
  summary: { readonly below: boolean; readonly right: boolean },
): MenuOption[] => [
  item('outline-group:rows', t('appGroupRows'), 'groupRows'),
  item('outline-group:cols', t('appGroupCols'), 'groupColumns'),
  item('outline-hide-detail:rows', t('appHideDetailRows'), 'hideRows'),
  item('outline-hide-detail:cols', t('appHideDetailCols'), 'hideColumns'),
  item('outline-summary-below', t('appOutlineSummaryBelow'), 'totalBelow', {
    checked: summary.below,
  }),
  item('outline-summary-right', t('appOutlineSummaryRight'), 'totalRight', {
    checked: summary.right,
  }),
]

export const ungroupOptions = (t: Translate): MenuOption[] => [
  item('outline-ungroup:rows', t('appUngroupRows'), 'ungroupRows'),
  item('outline-ungroup:cols', t('appUngroupCols'), 'ungroupColumns'),
  item('outline-show-detail:rows', t('appShowDetailRows'), 'showRows'),
  item('outline-show-detail:cols', t('appShowDetailCols'), 'showColumns'),
  item('outline-clear', t('appClearOutline'), 'outlineClear'),
]

export const noteOptions = (t: Translate): MenuOption[] => [
  item('note-open', t('appNewNote'), 'noteNew'),
  item('note-insert-picture', t('appNoteInsertPicture'), 'notePicture'),
  item('note-show-toggle', t('appShowHideNote'), 'noteShow'),
  item('note-show-all', t('appShowAllNotes'), 'notesAll'),
  item('notes-convert', t('appConvertToNotes'), 'noteConvert'),
  item('note-pictures-pane-toggle', t('appNotePicturesToggle'), 'notePane'),
]

export const freezeOptions = (t: Translate): MenuOption[] => [
  item('freeze-here', t('appFreezeAtSelection'), 'freezeHere'),
  item('freeze-top-row', t('appFreezeTopRow'), 'freezeTop'),
  item('freeze-first-col', t('appFreezeFirstCol'), 'freezeLeft'),
  item('unfreeze', t('appUnfreeze'), 'unfreeze'),
]

// ---- Shape Format, Picture Format ----

export const orderOptions = (t: Translate, prefix: 'front' | 'back'): MenuOption[] =>
  prefix === 'front'
    ? [
        item('visual:z:front', t('appVisualBringToFront'), 'orderFront'),
        item('visual:z:forward', t('appVisualBringForward'), 'orderForward'),
      ]
    : [
        item('visual:z:back', t('appVisualSendToBack'), 'orderBack'),
        item('visual:z:backward', t('appVisualSendBackward'), 'orderBackward'),
      ]

export const alignOptions = (t: Translate): MenuOption[] => [
  item('visual:align:left', t('appVisualAlignLeft'), 'objLeft'),
  item('visual:align:center', t('appVisualAlignCenter'), 'objCenter'),
  item('visual:align:right', t('appVisualAlignRight'), 'objRight'),
  item('visual:align:top', t('appVisualAlignTop'), 'objTop'),
  item('visual:align:middle', t('appVisualAlignMiddle'), 'objMiddle'),
  item('visual:align:bottom', t('appVisualAlignBottom'), 'objBottom'),
  item('visual:distribute:horizontal', t('appVisualDistributeH'), 'objDistributeH'),
  item('visual:distribute:vertical', t('appVisualDistributeV'), 'objDistributeV'),
]

export const rotateOptions = (t: Translate): MenuOption[] => [
  item('visual:rotate:cw', t('appVisualRotateCw'), 'rotateRight'),
  item('visual:rotate:ccw', t('appVisualRotateCcw'), 'rotateLeft'),
  item('visual:flip:v', t('appVisualFlipV'), 'flipVertical'),
  item('visual:flip:h', t('appVisualFlipH'), 'flipHorizontal'),
]

// ---- Chart Design ----

/** the parts of the selected chart its menus read */
export interface ChartMenuState {
  readonly isPie: boolean
  readonly hasAxes: boolean
  readonly canLabel: boolean
  readonly categoryCount: number
  readonly series: readonly ChartSeriesVisualState[]
  readonly legend?: string | undefined
  readonly axisTitles?:
    { category?: string | null | undefined; value?: string | null | undefined } | undefined
  readonly dataLabels?: string | undefined
  readonly grouping?: string | undefined
}

export function chartElementOptions(t: Translate, chart: ChartMenuState | null): MenuOption[] {
  const labels = chart?.dataLabels ?? 'none'
  const legend = chart?.legend ?? 'none'
  const labelValue = chart?.isPie ? 'percent' : 'value'
  return [
    item('chart-element-title', t('appChartElTitle'), 'elementTitle'),
    ...(chart?.hasAxes
      ? [
          item('chart-element-axis-cat', t('appChartElAxisCat'), 'elementAxisCategory', {
            checked: Boolean(chart.axisTitles?.category),
          }),
          item('chart-element-axis-val', t('appChartElAxisVal'), 'elementAxisValue', {
            checked: Boolean(chart.axisTitles?.value),
          }),
        ]
      : []),
    ...(chart?.canLabel
      ? [
          ...(chart.isPie
            ? [
                item(
                  'chart-labels:category-percent',
                  t('appChartElLabelsNamePct'),
                  'labelsNamePercent',
                  { checked: labels === 'category-percent' },
                ),
              ]
            : []),
          item(
            `chart-labels:${labelValue}`,
            t(chart.isPie ? 'appChartElLabelsPct' : 'appChartElLabelsValues'),
            chart.isPie ? 'labelsPercent' : 'labelsValue',
            { checked: labels === labelValue },
          ),
          item('chart-labels:none', t('appChartElLabelsNone'), 'labelsNone', {
            checked: labels === 'none',
          }),
        ]
      : []),
    ...(
      [
        ['right', 'appChartElLegendRight', 'legendRight'],
        ['top', 'appChartElLegendTop', 'legendTop'],
        ['bottom', 'appChartElLegendBottom', 'legendBottom'],
        ['left', 'appChartElLegendLeft', 'legendLeft'],
        ['none', 'appChartElLegendNone', 'legendNone'],
      ] as const
    ).map(([side, label, icon]) =>
      item(`chart-legend:${side}`, t(label), icon, { checked: legend === side }),
    ),
  ]
}

export function chartLayoutOptions(t: Translate, isPie: boolean): MenuOption[] {
  const labels = t(isPie ? 'appLayoutLabelsNamePct' : 'appLayoutLabelsValue')
  const names: Record<string, string> = {
    'chart-layout:1': t('appLayout1', { labels }),
    'chart-layout:2': t('appLayout2', { labels }),
    'chart-layout:3': t('appLayout3'),
    'chart-layout:4': t('appLayout4', { labels }),
  }
  return Object.entries(chartLayoutPresets(isPie)).map(([value, preset]) => ({
    value,
    label: names[value] ?? value,
    icon: <LayoutPreview preset={preset} />,
  }))
}

/** the quick layout the chart's legend and labels amount to, '' for none of them */
export function chartLayoutChoice(chart: ChartMenuState | null): string {
  if (!chart) return ''
  const match = Object.entries(chartLayoutPresets(chart.isPie)).find(
    ([, preset]) =>
      preset.legend === (chart.legend ?? 'none') &&
      // a family that takes no labels is laid out by its legend alone
      (!chart.canLabel || preset.dataLabels === (chart.dataLabels ?? 'none')),
  )
  return match?.[0] ?? ''
}

const PALETTE_LABELS = [
  ['office', 'appColorsOffice'],
  ['blue', 'appColorsBlue'],
  ['green', 'appColorsGreen'],
  ['warm', 'appColorsWarm'],
  ['gray', 'appColorsGray'],
] as const

export const chartColorOptions = (t: Translate): MenuOption[] =>
  PALETTE_LABELS.map(([palette, label]) => ({
    value: `chart-colors:${palette}`,
    label: t(label),
    icon: <ColorStrip colors={(CHART_PALETTES[palette] ?? []).slice(0, 6)} />,
  }))

/** the palette every series (every slice of a pie) is coloured from, '' for none of them */
export function chartColorChoice(chart: ChartMenuState | null): string {
  if (!chart) return ''
  const points = new Map(chart.series[0]?.pointColors?.map((point) => [point.index, point.color]))
  const colors = chart.isPie
    ? Array.from({ length: Math.min(chart.categoryCount, 64) }, (_, index) => points.get(index))
    : chart.series.slice(0, 24).map((series) => series.color)
  if (colors.length === 0) return ''
  const found = PALETTE_LABELS.find(([name]) => {
    const palette = CHART_PALETTES[name] ?? []
    return colors.every((color, index) => color?.toLowerCase() === palette[index % palette.length])
  })
  return found ? `chart-colors:${found[0]}` : ''
}

export function chartGroupingOptions(t: Translate, chart: ChartMenuState | null): MenuOption[] {
  // 'standard' is how line and area charts spell side by side in the file
  const current =
    chart?.grouping === 'stacked' || chart?.grouping === 'percentStacked'
      ? chart.grouping
      : 'clustered'
  return (
    [
      ['clustered', 'appGroupingClustered', 'barsClustered'],
      ['stacked', 'appGroupingStacked', 'chartStacked'],
      ['percentStacked', 'appGroupingPercent', 'barsPercent'],
    ] as const
  ).map(([grouping, label, icon]) =>
    item(`chart-grouping:${grouping}`, t(label), icon, { checked: current === grouping }),
  )
}
