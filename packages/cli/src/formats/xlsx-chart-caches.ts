import { parseRange, type RangeBounds } from '@genoffice/xlsx-gateway/domain/cell-address'
import { splitSheetRef } from '@genoffice/xlsx-gateway/domain/chart-visual'
import { escapeXmlText } from '@genoffice/xlsx-gateway/gateway/xlsx-chart'
import {
  chartCategoryVector,
  seriesOrientation,
} from '../../../../apps/sheets/src/renderer/chart-category-vector'

/** The cells a save changed, by the sheet's name in the written file; 'all' after rows or columns moved. */
export type TouchedCells = Map<string, { row: number; column: number }[] | 'all'>

export interface ChartCell {
  value: string | number | boolean
  /** the text the grid shows, number format applied */
  text: string
}

export interface ChartGrid {
  /** the range row by row; undefined is a blank cell */
  rows: readonly (readonly (ChartCell | undefined)[])[]
  /** row and column numbers of the sheet, not of the range */
  hiddenRows: ReadonlySet<number>
  hiddenColumns: ReadonlySet<number>
}

/** Nothing when the range cannot be read or a formula in it has no result. */
export type ReadChartRange = (
  sheetName: string,
  range: RangeBounds,
) => Promise<ChartGrid | undefined>

/** A reference longer than this (whole columns, mostly) keeps its cache. */
const MAX_CELLS = 100_000

const unescapeXml = (text: string) =>
  text
    .replaceAll('&lt;', '<')
    .replaceAll('&gt;', '>')
    .replaceAll('&quot;', '"')
    .replaceAll('&apos;', "'")
    .replaceAll('&amp;', '&')

/**
 * The chart part with its cached data read again from the cells, when one of its references
 * reaches into `touched`. A chart carries its own copy of the numbers and labels it draws. Excel
 * renews the copy on open; everything else that draws the file, this app's export included, shows
 * the copy as it is.
 *
 * All of a chart is renewed or nothing: a reference that changes its number of points while
 * another keeps its old ones would put values under the wrong labels. So a chart with a reference
 * that cannot be read here (a name, a union, another workbook) keeps its copy.
 */
export async function refreshChartCaches(
  chartXml: string,
  touched: TouchedCells,
  read: ReadChartRange,
): Promise<string> {
  const hiddenPlotted = /<(?:\w+:)?plotVisOnly val="(?:0|false)"/.test(chartXml)
  const refs = [...chartXml.matchAll(/<((?:\w+:)?)ser>[\s\S]*?<\/\1ser>/g)].flatMap((series) => {
    // the values say which way a label range of two dimensions runs
    const values = /<(?:\w+:)?(?:val|yVal)>[\s\S]*?<(?:\w+:)?f>([^<]*)</.exec(series[0])?.[1]
    const range = values === undefined ? undefined : rangeOf(values)?.range
    const orientation = range && seriesOrientation(range)
    const pattern = /<((?:\w+:)?)(num|str|multiLvlStr)Ref>[\s\S]*?<\/\1\2Ref>/g
    return [...series[0].matchAll(pattern)].map((ref) => {
      const [xml, ns, kind] = ref as unknown as [string, string, 'num' | 'str' | 'multiLvlStr']
      const parent = /<(?:\w+:)?(\w+)>\s*$/.exec(series[0].slice(0, ref.index))?.[1]
      const cache = new RegExp(`<${ns}${kind}Cache>[\\s\\S]*?</${ns}${kind}Cache>`).exec(xml)?.[0]
      const target = rangeOf(new RegExp(`<${ns}f>([^<]*)<`).exec(xml)?.[1] ?? '')
      return { at: series.index + ref.index, xml, ns, kind, parent, cache, target, orientation }
    })
  })
  const reached = refs.some(
    ({ cache, target }) => cache && target && reaches(touched.get(target.sheetName), target.range),
  )
  if (!reached) return chartXml
  let out = ''
  let from = 0
  for (const { at, xml, ns, kind, parent, cache, target, orientation } of refs) {
    // without a copy of its own it is drawn from the cells
    if (!cache) continue
    const grid = target && (await read(target.sheetName, target.range))
    if (!grid) return chartXml
    // a series keeps its name when the row or column of the headers is hidden
    const shown =
      hiddenPlotted || parent === 'tx'
        ? grid.rows.map((row) => [...row])
        : visible(grid, target.range)
    const formula = new RegExp(`<${ns}f>[^<]*</${ns}f>`).exec(xml)![0]
    const points = (texts: readonly (string | undefined)[], formats = '') =>
      texts
        .map((text, index) => {
          // a blank cell has no point: a gap in the chart, not a zero
          if (!text) return ''
          const own = new RegExp(`pt idx="${index}"( formatCode="[^"]*")`).exec(formats)?.[1] ?? ''
          return `<${ns}pt idx="${index}"${own}><${ns}v>${escapeXmlText(text)}</${ns}v></${ns}pt>`
        })
        .join('')
    const count = (length: number) => `<${ns}ptCount val="${length}"/>`
    const reference = (to: typeof kind, data: string) =>
      `<${ns}${to}Ref>${formula}<${ns}${to}Cache>${data}</${ns}${to}Cache></${ns}${to}Ref>`
    const labels = shown.map((row) => row.map((cell) => cell?.text))
    // labels that were numbers (years) and now hold text become a text reference, as in Excel
    const worded =
      (parent === 'cat' || parent === 'xVal') &&
      shown.flat().some((cell) => typeof cell?.value === 'string')
    let next: string
    if (kind === 'multiLvlStr') {
      const byRow = orientation === 'row'
      // one level for each row or column of labels, the one next to the values first
      const levels = (byRow ? labels : (labels[0] ?? []).map((_, c) => labels.map((row) => row[c])))
        .reverse()
        .map((level) => `<${ns}lvl>${points(level)}</${ns}lvl>`)
      const length = byRow ? (labels[0]?.length ?? 0) : labels.length
      next = reference(kind, count(length) + levels.join(''))
    } else if (kind === 'num' && !worded) {
      const format = new RegExp(`<${ns}formatCode>[^<]*</${ns}formatCode>`).exec(cache)?.[0] ?? ''
      const numbers = shown.flat().map((cell) => cell && plotted(cell.value))
      next = reference(kind, format + count(numbers.length) + points(numbers, cache))
    } else {
      const cached = Number(/ptCount val="(\d+)"/.exec(cache)?.[1] ?? 0)
      const texts = chartCategoryVector(labels, cached, orientation) as (string | undefined)[]
      next = reference('str', count(texts.length) + points(texts))
    }
    out += chartXml.slice(from, at) + next
    from = at + xml.length
  }
  return out + chartXml.slice(from)
}

function rangeOf(ref: string): { sheetName: string; range: RangeBounds } | undefined {
  const split = splitSheetRef(unescapeXml(ref))
  if (!split) return undefined
  try {
    const range = parseRange(split.range)
    const size = (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1)
    return size > MAX_CELLS ? undefined : { sheetName: split.sheetName, range }
  } catch {
    return undefined
  }
}

function reaches(
  cells: { row: number; column: number }[] | 'all' | undefined,
  range: RangeBounds,
): boolean {
  if (cells === undefined || cells === 'all') return cells === 'all'
  return cells.some(
    (cell) =>
      cell.row >= range.startRow &&
      cell.row <= range.endRow &&
      cell.column >= range.startColumn &&
      cell.column <= range.endColumn,
  )
}

/** Excel leaves the cells of hidden rows and columns out of a chart unless it is told to plot them. */
function visible(grid: ChartGrid, range: RangeBounds): (ChartCell | undefined)[][] {
  return grid.rows
    .filter((_, index) => !grid.hiddenRows.has(range.startRow + index))
    .map((row) => row.filter((_, index) => !grid.hiddenColumns.has(range.startColumn + index)))
}

/** What a chart plots for a cell: text, the empty text of a formula too, counts as 0. */
function plotted(value: ChartCell['value']): string {
  if (typeof value === 'string') return ERRORS.has(value) ? value : '0'
  return String(Number(value))
}

const ERRORS = new Set('#NULL! #DIV/0! #VALUE! #REF! #NAME? #NUM! #N/A #SPILL! #CALC!'.split(' '))
