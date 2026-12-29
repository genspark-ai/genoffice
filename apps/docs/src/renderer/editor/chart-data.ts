/**
 * The data of a chart in the document: what a new one starts with, and the
 * edits its data grid makes. Every edit goes from one ChartDisplay to the next;
 * `commitChartData` puts the result on the chart's node.
 */
import type { Editor } from '@tiptap/core'
import { closeHistory, redoNoScroll, undoNoScroll } from '@tiptap/pm/history'
import { NodeSelection } from '@tiptap/pm/state'
import {
  scatterXValues,
  type ChartDisplay,
  type ChartSeries,
  type NewChart,
} from '@genoffice/docx-engine'
import {
  SINGLE_SERIES_TYPES,
  STOCK_MAX_SERIES,
  STOCK_MIN_SERIES,
  chartKindOf,
  type ChartType,
} from '../components/chart-types'
import { withStepName, type UndoName } from '../commands/undo-names'
import { t } from '../i18n/locale'
import { selectChartForData } from './page-objects'
import { TRACK_IGNORE } from './revisions'

export const MAX_CATEGORIES = 200
export const MAX_SERIES = 50

/** the header row and the name column of the grid, next to the 0-based cells */
export const HEAD = -1

export interface GridCell {
  /** series index, or HEAD for the categories */
  row: number
  /** category index, or HEAD for the series names */
  col: number
}

// ---- a new chart ----

function seedSeries(type: ChartType): NewChart['series'] {
  const first = { name: t('ribbonSeriesN', { n: 1 }), values: [4, 6, 5] }
  if (type === 'stock')
    return [
      { name: t('ribbonChartHigh'), values: [55, 57, 57] },
      { name: t('ribbonChartLow'), values: [11, 12, 13] },
      { name: t('ribbonChartClose'), values: [32, 35, 34] },
    ]
  if (type === 'waterfall') return [{ ...first, values: [100, -40, 60] }]
  if (type === 'pie' || SINGLE_SERIES_TYPES.has(type)) return [first]
  return [first, { name: t('ribbonSeriesN', { n: 2 }), values: [2, 5, 7] }]
}

/** the chart a type starts as, with sample data */
export function newChartSpec(type: ChartType): NewChart {
  return {
    ...chartKindOf(type),
    title: t('ribbonChartTitlePh'),
    categories: [1, 2, 3].map((n) => t('ribbonCategoryN', { n })),
    series: seedSeries(type),
  }
}

/** a scatter point sits at the x its category names, as the saved chart will read back */
function placed(display: ChartDisplay): ChartDisplay {
  if (display.kind !== 'scatter') return display
  const xValues = scatterXValues(display.categories)
  return { ...display, series: display.series.map((s) => ({ ...s, xValues })) }
}

export function displayOfSpec(spec: NewChart): ChartDisplay {
  return placed({
    partPath: '',
    kind: spec.kind,
    ...(spec.layout ? { layout: spec.layout } : {}),
    ...(spec.horizontal ? { horizontal: true } : {}),
    title: spec.title,
    categories: spec.categories,
    series: spec.series,
  })
}

const chartAt = (editor: Editor, pos: number) => {
  const node = pos >= 0 && pos < editor.state.doc.content.size ? editor.state.doc.nodeAt(pos) : null
  return node?.type.name === 'docProtected' && node.attrs.chartDisplay ? node : null
}

export const chartDisplayAt = (editor: Editor, pos: number): ChartDisplay | null =>
  (chartAt(editor, pos)?.attrs.chartDisplay as ChartDisplay | undefined) ?? null

/** where the selected chart is; null when the selection is on something else */
export function selectedChartPos(editor: Editor): number | null {
  const { selection } = editor.state
  return selection instanceof NodeSelection && chartDisplayAt(editor, selection.from)
    ? selection.from
    : null
}

/** Puts a chart with sample data after the caret's block and selects it. Returns its position. */
export function insertNewChart(editor: Editor, type: ChartType): number | null {
  if (!editor.isEditable) return null
  const { state, view } = editor
  const { $from, to } = state.selection
  const pos = $from.depth > 0 ? $from.after(1) : to
  const genChart = newChartSpec(type)
  const node = state.schema.nodes.docProtected!.create({
    docxIndex: null,
    blockType: 'chart',
    label: t('ribbonChart'),
    genChart,
    chartDisplay: displayOfSpec(genChart),
  })
  const tr = closeHistory(state.tr).insert(pos, node)
  tr.setSelection(NodeSelection.create(tr.doc, pos)).scrollIntoView()
  withStepName('insert-chart', () => view.dispatch(tr))
  if (!chartAt(editor, pos)) return null
  // a plugin that marks the new block (track changes) replaces it, and the selection with it
  if (selectedChartPos(editor) !== pos)
    view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
  view.focus()
  return pos
}

// ---- what may be edited ----

/**
 * free: categories and series come and go; the file's chart part is written anew.
 * fixed: a chart another program made. Its part is patched in place to keep its
 * formatting, which reaches existing texts and numbers only.
 * view: a part the patcher does not write at all.
 */
export type ChartEditMode = 'free' | 'fixed' | 'view'

export function chartEditMode(display: ChartDisplay): ChartEditMode {
  if (display.partPath === '' || display.rebuildable) return 'free'
  return display.layout || display.kind === 'other' ? 'view' : 'fixed'
}

export function chartTypeOf(display: ChartDisplay): string {
  if (display.layout) return display.layout
  return display.kind === 'bar' && display.horizontal ? 'barH' : display.kind
}

export function seriesLimits(display: ChartDisplay): { min: number; max: number } {
  const type = chartTypeOf(display)
  if (type === 'stock') return { min: STOCK_MIN_SERIES, max: STOCK_MAX_SERIES }
  if (type === 'pie' || SINGLE_SERIES_TYPES.has(type as ChartType)) return { min: 1, max: 1 }
  return { min: 1, max: MAX_SERIES }
}

/** columns of the grid: a cache can hold values its categories do not name */
export function columnCount(display: ChartDisplay): number {
  let count = display.categories.length
  for (const s of display.series) if (s.values.length > count) count = s.values.length
  return count
}

export function canEditCell(display: ChartDisplay, { row, col }: GridCell): boolean {
  const mode = chartEditMode(display)
  if (mode === 'view' || (row === HEAD && col === HEAD)) return false
  if (mode === 'free') return true
  // the patcher writes c:cat and c:val: the x/y pairs of a scatter chart are neither
  const pairs = display.kind === 'scatter' || display.kind === 'bubble'
  if (row === HEAD) return !pairs && col < display.categories.length
  const series = display.series[row]
  if (!series) return false
  if (col === HEAD) return series.name !== undefined
  // a gap has no point in the file to write the number to
  return !pairs && typeof series.values[col] === 'number'
}

// ---- texts and numbers ----

/** a typed or pasted number; null when the text is not one */
export function parseNumber(text: string): number | null {
  let s = text
    .normalize('NFKC')
    .replace(/[\s'\u2019\p{Sc}]/gu, '')
    .replace(/\u2212/g, '-')
  const percent = s.endsWith('%')
  if (percent) s = s.slice(0, -1)
  if (/^[-+]?\d{1,3}(,\d{3})+(\.\d*)?$/.test(s)) s = s.replace(/,/g, '')
  // a decimal comma, with or without points between the thousands
  else if (/^[-+]?(\d{1,3}(\.\d{3})+|\d*),\d*$/.test(s)) s = s.replace(/\./g, '').replace(',', '.')
  if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s)) return null
  const n = Number(s)
  return Number.isFinite(n) ? (percent ? n / 100 : n) : null
}

export function cellText(display: ChartDisplay, { row, col }: GridCell): string {
  if (row === HEAD) return col === HEAD ? '' : (display.categories[col] ?? '')
  const series = display.series[row]
  if (col === HEAD) return series?.name ?? t('editorChartSeries', { num: row + 1 })
  const value = series?.values[col]
  return value === null || value === undefined ? '' : String(value)
}

/**
 * Cells of copied text: tabs between them, a line each row, quotes around one
 * that holds either. Reading stops past the largest grid.
 */
export function parseCells(text: string): string[][] {
  const rows: string[][] = []
  let row: string[] = []
  let cell = ''
  let quoted = false
  const endRow = () => {
    row.push(cell)
    rows.push(row)
    row = []
    cell = ''
  }
  let i = 0
  for (; i < text.length && rows.length <= MAX_SERIES; i++) {
    const ch = text[i]!
    if (quoted) {
      if (ch !== '"') cell += ch
      else if (text[i + 1] === '"') {
        cell += '"'
        i++
      } else quoted = false
    } else if (ch === '"' && cell === '') quoted = true
    else if (ch === '\t') {
      row.push(cell)
      cell = ''
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++
      endRow()
    } else cell += ch
  }
  // the line break a spreadsheet ends its copy with starts no further row
  if (i >= text.length && (cell !== '' || row.length > 0)) endRow()
  return rows.map((r) => r.slice(0, MAX_CATEGORIES + 1).map((c) => c.replace(/[\r\n]+/g, ' ')))
}

// ---- edits ----

const withSeries = (
  display: ChartDisplay,
  row: number,
  change: (series: ChartSeries) => ChartSeries,
): ChartDisplay => ({
  ...display,
  series: display.series.map((s, i) => (i === row ? change(s) : s)),
})

/** The chart with a cell's new text; the same chart when the text says nothing new. */
export function setCell(display: ChartDisplay, cell: GridCell, text: string): ChartDisplay {
  if (!canEditCell(display, cell) || text === cellText(display, cell)) return display
  const { row, col } = cell
  if (row === HEAD) {
    const categories = [...display.categories]
    while (categories.length < col) categories.push('')
    categories[col] = text
    return placed({ ...display, categories })
  }
  if (col === HEAD) return withSeries(display, row, (s) => ({ ...s, name: text }))
  const value = parseNumber(text)
  if (value === null && (text.trim() !== '' || chartEditMode(display) !== 'free')) return display
  if ((display.series[row]!.values[col] ?? null) === value) return display
  return withSeries(display, row, (s) => {
    const values = [...s.values]
    while (values.length < col) values.push(null)
    values[col] = value
    return { ...s, values }
  })
}

const nextCategory = (n: number) => t('ribbonCategoryN', { n })
const nextSeries = (n: number) => t('ribbonSeriesN', { n })

/** the chart resized to so many categories and series, new ones empty and at the end */
function grown(display: ChartDisplay, cols: number, rows: number): ChartDisplay {
  const categories = [...display.categories]
  while (categories.length < cols) categories.push(nextCategory(categories.length + 1))
  const fit = (values: (number | null)[]) =>
    Array.from({ length: categories.length }, (_, i) => values[i] ?? null)
  const series = display.series.map((s) => ({ ...s, values: fit(s.values) }))
  while (series.length < rows) series.push({ name: nextSeries(series.length + 1), values: fit([]) })
  return placed({ ...display, categories, series })
}

export const canAddCategory = (display: ChartDisplay): boolean =>
  chartEditMode(display) === 'free' && columnCount(display) < MAX_CATEGORIES

export const canAddSeries = (display: ChartDisplay): boolean =>
  chartEditMode(display) === 'free' && display.series.length < seriesLimits(display).max

export const canRemoveCategory = (display: ChartDisplay): boolean =>
  chartEditMode(display) === 'free' && columnCount(display) > 1

export const canRemoveSeries = (display: ChartDisplay): boolean =>
  chartEditMode(display) === 'free' && display.series.length > seriesLimits(display).min

export const addCategory = (display: ChartDisplay): ChartDisplay =>
  canAddCategory(display) ? grown(display, columnCount(display) + 1, 0) : display

export function addSeries(display: ChartDisplay): ChartDisplay {
  if (!canAddSeries(display)) return display
  const next = grown(display, columnCount(display), display.series.length + 1)
  if (next.kind !== 'stock') return next
  // a stock chart's fourth series is the open, and it is read first
  const open = { ...next.series.at(-1)!, name: t('ribbonChartOpen') }
  return { ...next, series: [open, ...next.series.slice(0, -1)] }
}

export function removeCategory(display: ChartDisplay, col: number): ChartDisplay {
  if (!canRemoveCategory(display)) return display
  const without = <T>(list: T[]): T[] => list.filter((_, i) => i !== col)
  return placed({
    ...display,
    categories: without(display.categories),
    series: display.series.map((s) => ({
      ...s,
      values: without(s.values),
      ...(s.pointColors ? { pointColors: without(s.pointColors) } : {}),
    })),
  })
}

export const removeSeries = (display: ChartDisplay, row: number): ChartDisplay =>
  canRemoveSeries(display)
    ? { ...display, series: display.series.filter((_, i) => i !== row) }
    : display

/**
 * Copied cells laid over the grid from `at` on. A block larger than the grid
 * adds categories and series as far as the chart takes them. On the corner the
 * block is the whole sheet, headers included: what the grid held beyond it goes.
 */
export function pasteCells(display: ChartDisplay, at: GridCell, cells: string[][]): ChartDisplay {
  const width = cells.reduce((w, r) => Math.max(w, r.length), 0)
  const cols = Math.min(at.col + width, MAX_CATEGORIES)
  const { min, max } = seriesLimits(display)
  const rows = Math.min(at.row + cells.length, max)
  let next = display
  if (chartEditMode(display) === 'free') {
    next = grown(display, Math.max(cols, columnCount(display)), rows)
    if (at.row === HEAD && at.col === HEAD && cols >= 1 && rows >= 1) {
      next = placed({
        ...next,
        categories: next.categories.slice(0, cols),
        series: next.series
          .slice(0, Math.max(rows, min))
          .map((s) => ({ ...s, values: s.values.slice(0, cols) })),
      })
    }
  }
  cells.forEach((line, r) =>
    line.forEach((text, c) => {
      const cell = { row: at.row + r, col: at.col + c }
      if (cell.row >= next.series.length || cell.col >= columnCount(next)) return
      // a pasted text among the numbers is a missing value, not the sample number it lands on
      const value = cell.row !== HEAD && cell.col !== HEAD
      next = setCell(next, cell, value && parseNumber(text) === null ? '' : text.trim())
    }),
  )
  return next
}

// ---- the document ----

export interface ChartCommit {
  /** edits with the same id are one undo step, however long they take */
  session?: string
  /** starts a new undo step */
  fresh: boolean
  name?: UndoName
}

/** Writes a chart's data to its node, which stays selected. False when nothing changed. */
export function commitChartData(
  editor: Editor,
  pos: number,
  next: ChartDisplay,
  { session, fresh, name = 'label:ribbonChartData' }: ChartCommit,
): boolean {
  const node = chartAt(editor, pos)
  if (!node || !editor.isEditable || node.attrs.chartDisplay === next) return false
  const gen = node.attrs.genChart as NewChart | null
  const tr = editor.state.tr.setNodeMarkup(pos, undefined, {
    ...node.attrs,
    chartDisplay: next,
    genChart: gen && {
      ...gen,
      categories: next.categories,
      series: next.series.map((s) => ({ name: s.name ?? '', values: s.values })),
    },
  })
  tr.setSelection(NodeSelection.create(tr.doc, pos))
  // the data of a chart is not tracked, in Word either: tracked, each key would leave a copy
  tr.setMeta(TRACK_IGNORE, true)
  if (fresh) closeHistory(tr)
  // the history joins the edits of one composition whatever the pause between them
  if (session) tr.setMeta('composition', session)
  withStepName(name, () => editor.view.dispatch(tr))
  return true
}

export const CHART_DATA_POP = 'chart-data-pop'

/** Undo or redo while the data grid has the focus: it keeps it. False when it has not. */
export function chartDataHistory(editor: Editor, side: 'undo' | 'redo'): boolean {
  if (!document.activeElement?.closest(`.${CHART_DATA_POP}`)) return false
  const run = side === 'undo' ? undoNoScroll : redoNoScroll
  run(editor.state, editor.view.dispatch.bind(editor.view))
  return true
}

/** asks the data popover to open; `detail` is the chart's position */
export const OPEN_CHART_DATA = 'ai-docs-open-chart-data'

export const openChartData = (pos: number): void => {
  window.dispatchEvent(new CustomEvent<number>(OPEN_CHART_DATA, { detail: pos }))
}

/** Select Data: goes to a chart and opens its data. False when the document has none. */
export function openDataOfChart(editor: Editor): boolean {
  if (!selectChartForData(editor)) return false
  openChartData(editor.state.selection.from)
  return true
}
