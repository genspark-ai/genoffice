import { parseRange, type RangeBounds } from '@genoffice/xlsx-gateway/domain/cell-address'
import { splitSheetRef } from '@genoffice/xlsx-gateway/domain/chart-visual'
import { escapeXmlText } from '@genoffice/xlsx-gateway/gateway/xlsx-chart'
import { decodeXmlText } from '@genoffice/xlsx-gateway/gateway/xlsx-escapes'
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

/**
 * The chart part with its cached data read again from the cells, when one of its references
 * reaches into `touched`. A chart carries its own copy of the numbers and labels it draws. Excel
 * renews the copy on open; everything else that draws the file, this app's export included, shows
 * the copy as it is.
 *
 * All of a chart is renewed or nothing: a reference that changes its number of points while
 * another keeps its old ones would put values under the wrong labels. So a chart with a reference
 * that cannot be read here (a name, a union, another workbook) keeps its copy. Only the copies
 * themselves are replaced: a reference can hold more, like the range of a chart's own filter.
 */
export async function refreshChartCaches(
  chartXml: string,
  touched: TouchedCells,
  read: ReadChartRange,
): Promise<string> {
  // a pivot chart draws the pivot without its totals, which its references cover
  if (/<(?:\w+:)?pivotSource\b/.test(chartXml)) return chartXml
  const hiddenPlotted = /<(?:\w+:)?plotVisOnly val="(?:0|false)"/.test(chartXml)
  // series the chart's own filter leaves out (c15:ser) are not drawn and have no plain reference
  const everySeries = chartXml.matchAll(/<((?!c15:)(?:\w+:)?)ser>[\s\S]*?<\/\1ser>/g)
  const refs = [...everySeries].flatMap((series) => {
    // the values say which way a label range of two dimensions runs
    const values = /<(?:\w+:)?(?:val|yVal)>[\s\S]*?<(?:\w+:)?f>([^<]*)</.exec(series[0])?.[1]
    const range = values === undefined ? undefined : rangeOf(values)?.range
    const orientation = range && seriesOrientation(range)
    return [...series[0].matchAll(REFERENCE)].flatMap((ref) => {
      const formula = /<(?:\w+:)?f>([^<]*)</.exec(ref[0])?.[1] ?? ''
      const cache = CACHE.exec(ref[0])
      // without a copy it is drawn from the cells; with its cells deleted it stays as it was
      if (!cache || formula.includes('#REF!')) return []
      const parent = /<(?:\w+:)?(\w+)>\s*$/.exec(series[0].slice(0, ref.index))?.[1]
      const at = series.index + ref.index
      return {
        at,
        xml: ref[0],
        prefix: series[1],
        cache,
        parent,
        target: rangeOf(formula),
        orientation,
      }
    })
  })
  const reached = refs.some(
    ({ target }) => target && reaches(touched.get(target.sheetName), target.range),
  )
  if (!reached) return chartXml
  let out = ''
  let from = 0
  for (const { at, xml, prefix, cache, parent, target, orientation } of refs) {
    const grid = target && (await read(target.sheetName, target.range))
    if (!grid) return chartXml
    const [whole, open, kind, old, close] = cache as unknown as string[]
    // the points of c15 caches are c: elements too; an empty cache has none to tell it by
    const ns = /<((?:\w+:)?)(?:ptCount|lvl|formatCode)\b/.exec(old)?.[1] ?? prefix
    // a series keeps its name when the row or column of the headers is hidden
    const shown =
      hiddenPlotted || parent === 'tx'
        ? grid.rows.map((row) => [...row])
        : visible(grid, target.range)
    const points = (texts: readonly (string | undefined)[], formats?: Map<string, string>) =>
      texts
        .map((text, index) => {
          // a blank cell has no point: a gap in the chart, not a zero
          if (!text) return ''
          const own = formats?.get(`${index}`) ?? ''
          return `<${ns}pt idx="${index}"${own}><${ns}v>${escapeXmlText(text)}</${ns}v></${ns}pt>`
        })
        .join('')
    const count = (length: number) => `<${ns}ptCount val="${length}"/>`
    const cached = Number(/ptCount val="(\d+)"/.exec(old)?.[1] ?? 0)
    const labels = shown.map((row) => row.map((cell) => cell?.text))
    const across = labels[0]?.length ?? 0
    // labels that were numbers (years) and now hold text become a text reference, as in Excel
    const worded =
      kind === 'num' &&
      (parent === 'cat' || parent === 'xVal') &&
      shown.flat().some((cell) => typeof cell?.value === 'string' && !ERRORS.has(cell.value))
    let data: string
    if (kind === 'multiLvlStr') {
      // a series of one value does not say which way its labels run; their old number does
      const byRow = orientation
        ? orientation === 'row'
        : cached === across && cached !== labels.length
      // one level for each row or column of labels, the one next to the values first
      const levels = byRow ? labels : (labels[0] ?? []).map((_, c) => labels.map((row) => row[c]))
      const lvl = (level: (string | undefined)[]) => `<${ns}lvl>${points(level)}</${ns}lvl>`
      data = count(byRow ? across : labels.length) + [...levels].reverse().map(lvl).join('')
    } else if (kind === 'num' && !worded) {
      const format = new RegExp(`<${ns}formatCode>[^<]*</${ns}formatCode>`).exec(old)?.[0] ?? ''
      const own = old.matchAll(/pt idx="(\d+)"( formatCode="[^"]*")/g)
      const formats = new Map([...own].map((point) => [point[1]!, point[2]!]))
      const numbers = shown.flat().map((cell) => cell && plotted(cell.value))
      data = format + count(numbers.length) + points(numbers, formats)
    } else {
      const texts =
        parent === 'tx' && cached === 1
          ? // a name over several cells that Excel keeps as one
            [labels.flat().filter(Boolean).join(' ')]
          : (chartCategoryVector(labels, cached, orientation) as (string | undefined)[])
      data = count(texts.length) + points(texts)
    }
    // with every cell of the labels hidden there is no copy, as in Excel, which does not open a
    // file with an empty one of this kind
    const none = kind === 'dlblRange' && !shown.flat().length
    let next = xml.replace(whole!, () => (none ? '' : open + data + close))
    if (worded) next = next.replace(/(<\/?(?:\w+:)?)num(Ref|Cache)>/g, '$1str$2>')
    out += chartXml.slice(from, at) + next
    from = at + xml.length
  }
  return out + chartXml.slice(from)
}

/** A reference into cells with the copy of their data in it; the c15 ones are data labels from cells. */
const REFERENCE =
  /<((?:\w+:)?)(numRef|strRef|multiLvlStrRef|datalabelsRange|dlblFTEntry)>[\s\S]*?<\/\1\2>/g
const CACHE =
  /(<(?:\w+:)?(num|str|multiLvlStr|dlblRange|dlblFieldTable)Cache>)([\s\S]*?)(<\/(?:\w+:)?\2Cache>)/

function rangeOf(ref: string): { sheetName: string; range: RangeBounds } | undefined {
  const split = splitSheetRef(decodeXmlText(ref))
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

/**
 * What a chart plots for a cell: text, the empty text of a formula too, counts as 0. So does an
 * error, as in Excel, which does not open a file with any other than #N/A among the numbers.
 */
function plotted(value: ChartCell['value']): string {
  if (typeof value === 'string') return value === '#N/A' ? value : '0'
  return String(Number(value))
}

const ERRORS = new Set('#NULL! #DIV/0! #VALUE! #REF! #NAME? #NUM! #N/A #SPILL! #CALC!'.split(' '))
