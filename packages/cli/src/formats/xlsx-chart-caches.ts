import { parseRange, type RangeBounds } from '@genoffice/xlsx-gateway/domain/cell-address'
import { splitSheetRef } from '@genoffice/xlsx-gateway/domain/chart-visual'
import {
  chartCategoryVector,
  seriesOrientation,
} from '../../../../apps/sheets/src/renderer/chart-category-vector'

/** The cells a save changed, by the sheet's name in the written file; 'all' after rows or columns moved. */
export type TouchedCells = Map<string, { row: number; column: number }[] | 'all'>

export interface ChartCell {
  value: string | number | boolean | null
  /** the text the grid shows, number format applied */
  text: string
}

export interface ChartGrid {
  /** the range row by row; undefined is a blank cell */
  rows: readonly (readonly (ChartCell | undefined)[])[]
  /** row and column numbers of the sheet, not of the range */
  hiddenRows: ReadonlySet<number>
  hiddenColumns: ReadonlySet<number>
  /** a formula in the range has no result to draw */
  pending: boolean
}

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
const escapeXml = (text: string) =>
  text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')

/**
 * The chart part with the cached data of every reference into `touched` read again from its cells.
 * A chart carries its own copy of the numbers and labels it draws. Excel renews the copy on open;
 * everything else that draws the file, this app's export included, shows the copy as it is.
 */
export async function refreshChartCaches(
  chartXml: string,
  touched: TouchedCells,
  read: ReadChartRange,
): Promise<string> {
  const hiddenPlotted = /<(?:\w+:)?plotVisOnly val="(?:0|false)"/.test(chartXml)
  let out = ''
  let from = 0
  // one series at a time: its values say which way a two-dimensional label range runs
  for (const part of chartXml.matchAll(/<((?:\w+:)?)ser>[\s\S]*?<\/\1ser>/g)) {
    const values = /<(?:\w+:)?(?:val|yVal)>[\s\S]*?<(?:\w+:)?f>([^<]*)</.exec(part[0])?.[1]
    const orientation = values === undefined ? undefined : orientationOf(values)
    let series = ''
    let at = 0
    for (const ref of part[0].matchAll(/<((?:\w+:)?)(num|str)Ref>[\s\S]*?<\/\1\2Ref>/g)) {
      const next = await refreshReference(
        ref[0],
        ref[1]!,
        ref[2] === 'num',
        /<(?:\w+:)?cat>\s*$/.test(part[0].slice(0, ref.index)),
      )
      series += part[0].slice(at, ref.index) + next
      at = ref.index + ref[0].length
    }
    out += chartXml.slice(from, part.index) + series + part[0].slice(at)
    from = part.index + part[0].length

    async function refreshReference(
      xml: string,
      ns: string,
      wasNumeric: boolean,
      labels: boolean,
    ): Promise<string> {
      const cachePattern = new RegExp(`<${ns}(num|str)Cache>[\\s\\S]*?</${ns}\\1Cache>`)
      const cache = cachePattern.exec(xml)?.[0]
      const target = rangeOf(new RegExp(`<${ns}f>([^<]*)<`).exec(xml)?.[1] ?? '')
      if (!cache || !target || !reaches(touched.get(target.sheetName), target.range)) return xml
      const grid = await read(target.sheetName, target.range)
      if (!grid || grid.pending) return xml
      const shown = hiddenPlotted ? grid.rows : visible(grid, target.range)
      // labels that were numbers (years) and now hold text become a text reference, as in Excel
      const numeric =
        wasNumeric && !(labels && shown.flat().some((cell) => typeof cell?.value === 'string'))
      const cached = Number(/ptCount val="(\d+)"/.exec(cache)?.[1] ?? 0)
      const cells = numeric
        ? shown.flat()
        : chartCategoryVector(
            shown.map((row) => row.map((cell) => cell?.text)),
            cached,
            orientation,
          )
      const points = cells.map((cell, index) => {
        const text = typeof cell === 'object' && cell ? plotted(cell.value) : String(cell ?? '')
        // a blank cell has no point: a gap in the chart, not a zero
        if (text === '') return ''
        const own = numeric
          ? (new RegExp(`pt idx="${index}"( formatCode="[^"]*")`).exec(cache)?.[1] ?? '')
          : ''
        return `<${ns}pt idx="${index}"${own}><${ns}v>${escapeXml(text)}</${ns}v></${ns}pt>`
      })
      const format = numeric
        ? (new RegExp(`<${ns}formatCode>[^<]*</${ns}formatCode>`).exec(cache)?.[0] ?? '')
        : ''
      const count = `<${ns}ptCount val="${cells.length}"/>`
      const data = `${format}${count}${points.join('')}`
      if (wasNumeric && !numeric) {
        const formula = new RegExp(`<${ns}f>[^<]*</${ns}f>`).exec(xml)?.[0] ?? ''
        return `<${ns}strRef>${formula}<${ns}strCache>${data}</${ns}strCache></${ns}strRef>`
      }
      const tag = `${ns}${numeric ? 'num' : 'str'}Cache`
      return xml.replace(cache, () => `<${tag}>${data}</${tag}>`)
    }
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

function orientationOf(ref: string) {
  const range = rangeOf(ref)?.range
  return range && seriesOrientation(range)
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

/** What a chart plots for a cell: text counts as 0, an error value keeps its name. */
function plotted(value: ChartCell['value']): string {
  if (value === null || value === '') return ''
  if (typeof value === 'number') return String(value)
  if (typeof value === 'boolean') return value ? '1' : '0'
  return /^#[A-Z0-9/!?_]+$/.test(value) ? value : '0'
}
