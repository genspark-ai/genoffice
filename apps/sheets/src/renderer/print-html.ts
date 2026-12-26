/// Lays a sheet out as printed pages from the live Univer model — display
/// strings (number formats applied), cell styles, merges, and the sheet's
/// effective page setup (print areas, repeated titles, manual breaks,
/// gridlines, headings, header/footer). Every page is an explicitly sized
/// paper box with its header/footer inside, so the same HTML serves the
/// preview, the system print and the PDF export, and a job may carry
/// several sheets with different paper or orientation.

import { BorderStyleTypes } from '@univerjs/core'
import { htmlLang, type Lang } from '@genoffice/i18n'
import { columnIndex, columnLabel } from '@genoffice/xlsx-gateway/domain/cell-address'

import type { WorkbookExportPdfRequest } from '../shared/desktop-api'
import { MAX_PRINT_HTML_CHARS } from '../shared/ipc-channels'
import { centerAcrossRunEnd, isCenterAcross } from './center-across'
import type { HeaderFooterParts } from './edit-journal'
import { expandHeaderFooterCodes } from './print-hf-codes'
import {
  bodyColumns,
  bodyRows,
  planPrintPages,
  type IndexSpan,
  type PaginationInput,
  type PrintArea,
  type PrintPage,
} from './print-paginate'
import {
  fitToPageScale,
  MAX_PRINT_SCALE,
  MIN_PRINT_SCALE,
  type PrintAreaHeights,
} from './print-scale'
import type { EffectivePageSetup, HeaderFooterPair, PrintMargins } from './print-settings'
import type { PrintVisual, PrintVisualSnapshot } from './print-visuals'
import { getLang, t } from './i18n/locale'

export class PrintError extends Error {}

/// A `&G` picture resolved to bytes for the print pages.
export interface HeaderFooterPictureImage {
  readonly dataUrl: string
  readonly widthPt: number
  readonly heightPt: number
}

/// Pictures keyed by VML slot: L/C/R × H/F plus an EVEN or FIRST suffix for
/// the page variants (`LH`, `CFFIRST`, `RHEVEN`).
export type HeaderFooterPictures = ReadonlyMap<string, HeaderFooterPictureImage>

/// Pictures for the three sections of one header or footer.
export interface SectionPictures {
  readonly left?: HeaderFooterPictureImage | undefined
  readonly center?: HeaderFooterPictureImage | undefined
  readonly right?: HeaderFooterPictureImage | undefined
}

type PageVariant = 'odd' | 'even' | 'first'

/// Excel prints gridlines as hairlines.
const GRIDLINE_PT = 0.75
/// The row/column heading strip (8.5pt text, padding, border).
const HEADING_ROW_HEIGHT_PT = 14
const HEADING_COLUMN_WIDTH_PT = 24
/// Header/footer text size before scaleWithDoc applies.
const HEADER_FOOTER_FONT_SIZE_PT = 9

/** UI-language CJK fallback for the print stack (mirrors the :lang() variables in styles.css) */
function printCjkFonts(lang: Lang): string {
  switch (lang) {
    case 'ja':
      return "'Hiragino Sans', 'Hiragino Kaku Gothic ProN', 'Yu Gothic UI', 'Yu Gothic', 'Meiryo'"
    case 'ko':
      return "'Apple SD Gothic Neo', 'Malgun Gothic'"
    case 'zh-TW':
      return "'PingFang TC', 'Microsoft JhengHei'"
    default:
      return "'PingFang SC'"
  }
}

/// Cells one print area may lay out. Pages build their HTML lazily and an
/// export too large for one request goes in parts (printRequestParts), so the
/// cap bounds the layout itself: Excel prints sheets of tens of thousands of
/// rows (3,651 rows by 21 columns run to almost 2,000 pages).
const MAX_PRINT_CELLS = 2_000_000

/**
 * Univer dimension boundary: a corrupt workbook can report NaN/negative
 * widths/heights, which previously flowed into colgroup styles, left/top
 * accumulators, and scale math as NaNpt. Clamp to a finite positive value.
 */
function finitePt(value: number, fallback: number): number {
  if (!Number.isFinite(value) || value < 0) return fallback
  return Math.min(value, 100000)
}

/// The slice of the Univer facade the layout needs (structural, so the
/// caller passes the FWorksheet through a cast).
export interface PrintWorksheet {
  getLastRow(): number
  getLastColumn(): number
  getRowHeight(row: number): number
  getColumnWidth(column: number): number
  /// Hidden rows/columns do not print (Excel); absent in older fakes.
  getSheet?(): {
    getRowVisible(row: number): boolean
    getColVisible(column: number): boolean
    getMaxColumns?(): number
    /// The stored cells, to tell an empty cell without formatting it.
    getCellMatrix?(): {
      getRow(row: number): Record<number, StoredCell | null | undefined> | null | undefined
    }
  }
  getMergedRanges(): {
    getRow(): number
    getColumn(): number
    getWidth(): number
    getHeight(): number
  }[]
  getRange(
    row: number,
    column: number,
    numRows: number,
    numColumns: number,
  ): {
    getDisplayValues(): string[][]
    getValues(): unknown[][]
  }
  getRange(row: number, column: number): { getCellStyleData(): PrintCellStyle | null }
}

interface StoredCell {
  readonly s?: unknown
  readonly v?: unknown
  readonly p?: unknown
  readonly f?: unknown
}

function holdsContent(cell: StoredCell | null | undefined): boolean {
  if (!cell) return false
  return (cell.v !== undefined && cell.v !== null && cell.v !== '') || !!cell.p || !!cell.f
}

/// The IStyleData fields the layout reads (all optional in Univer).
interface PrintCellStyle {
  readonly bl?: number
  readonly it?: number
  readonly ul?: { s?: number; t?: number } | null
  readonly st?: { s?: number } | null
  readonly fs?: number
  readonly ff?: string | null
  readonly cl?: { rgb?: string | null } | null
  readonly bg?: { rgb?: string | null } | null
  readonly ht?: number
  readonly vt?: number
  readonly tb?: number
  readonly bd?: Partial<
    Record<'t' | 'b' | 'l' | 'r', { s?: number; cl?: { rgb?: string | null } | null } | null>
  > | null
}

/// Print weight of a cell border by Univer BorderStyleTypes value: Excel
/// prints thin at 0.75pt (1px @ 96dpi), medium at 1.5pt and thick at
/// 2.25pt — the same 1 : 2 : 3 ladder the grid draws. Dash patterns keep
/// printing solid (unchanged); only the weight is mapped here.
/// A NONE edge is the row/column-default blocker (NO_BORDER_STYLE), not a line.
function borderEdge(
  style: PrintCellStyle | null | undefined,
  key: 't' | 'b' | 'l' | 'r',
): NonNullable<NonNullable<PrintCellStyle['bd']>['t']> | undefined {
  const edge = style?.bd?.[key]
  return edge == null || edge.s === BorderStyleTypes.NONE ? undefined : edge
}

export function printBorderWidthPt(style: number | undefined): number {
  switch (style) {
    case BorderStyleTypes.MEDIUM:
    case BorderStyleTypes.MEDIUM_DASHED:
    case BorderStyleTypes.MEDIUM_DASH_DOT:
    case BorderStyleTypes.MEDIUM_DASH_DOT_DOT:
      return 1.5
    case BorderStyleTypes.THICK:
      return 2.25
    default:
      return 0.75
  }
}

/// OOXML paper-size code → Electron pageSize (custom sizes in inches).
/// ECMA-376 §18.3.1.70: unmapped codes previously fell back to A4 and
/// mis-scaled B4/B5/Folio/Statement output.
const PAPER_SIZES: Record<number, WorkbookExportPdfRequest['pageSize']> = {
  1: 'Letter',
  2: 'Letter',
  3: 'Tabloid',
  4: { width: 17, height: 11 },
  5: 'Legal',
  6: { width: 5.5, height: 8.5 },
  7: { width: 7.25, height: 10.5 },
  8: 'A3',
  9: 'A4',
  10: 'A4',
  11: 'A5',
  12: { width: 9.84, height: 13.9 },
  13: { width: 7.17, height: 10.12 },
  14: { width: 8.5, height: 13 },
  15: { width: 8.46, height: 10.83 },
  16: { width: 10, height: 14 },
  18: 'Letter',
}

const NAMED_PAPER_INCHES: Record<string, readonly [number, number]> = {
  Letter: [8.5, 11],
  Tabloid: [11, 17],
  Legal: [8.5, 14],
  A3: [11.69, 16.54],
  A4: [8.27, 11.69],
  A5: [5.83, 8.27],
}

export interface PaperGeometry {
  readonly pageSize: WorkbookExportPdfRequest['pageSize']
  readonly landscape: boolean
  /// Oriented paper size.
  readonly widthIn: number
  readonly heightIn: number
}

export function paperGeometry(
  paperSize: number,
  orientation: 'portrait' | 'landscape',
): PaperGeometry {
  const pageSize = PAPER_SIZES[paperSize] ?? 'A4'
  const [portraitWidth, portraitHeight] =
    typeof pageSize === 'string'
      ? (NAMED_PAPER_INCHES[pageSize] ?? NAMED_PAPER_INCHES.A4 ?? [8.27, 11.69])
      : [pageSize.width, pageSize.height]
  const landscape = orientation === 'landscape'
  return {
    pageSize,
    landscape,
    widthIn: landscape ? portraitHeight : portraitWidth,
    heightIn: landscape ? portraitWidth : portraitHeight,
  }
}

export interface SheetPrintOptions {
  /// Manual page breaks (0-based index of the row/column that starts a page).
  readonly breaks?: { rowBreaks: readonly number[]; colBreaks: readonly number[] } | null
  /// Print this A1 range instead of the sheet's print area (Excel's "Print Selection").
  readonly selection?: string | null
  readonly now?: Date
  /// Width in points of a text set in a CSS font. With it the default print
  /// range takes in the columns a text runs into, as Excel's does.
  readonly measureTextPt?: ((text: string, font: string) => number) | undefined
}

/// One laid-out page before the job-wide numbering is known.
export interface SheetPrintPageRecord {
  readonly body: string
  readonly page: PrintPage
}

/// The sheet's header/footer texts by page variant (null variant = off).
export interface SheetHeaderFooter {
  readonly odd: HeaderFooterPair
  readonly first: HeaderFooterPair | null
  readonly even: HeaderFooterPair | null
}

export interface SheetPrintDocument {
  readonly sheetName: string
  readonly fileName: string
  readonly paper: PaperGeometry
  readonly margins: PrintMargins
  /// Content scale actually applied (fit-to-page resolved).
  readonly scale: number
  readonly headerFooterScale: number
  readonly pictures: HeaderFooterPictures
  readonly headerFooter: SheetHeaderFooter
  readonly css: string
  readonly pages: readonly SheetPrintPageRecord[]
  readonly now: Date
}

export function layoutSheetPrint(
  worksheet: PrintWorksheet,
  setup: EffectivePageSetup,
  fileName: string,
  sheetName: string,
  pictures: HeaderFooterPictures = new Map(),
  visuals: PrintVisualSnapshot = { visuals: [], css: '' },
  options: SheetPrintOptions = {},
): SheetPrintDocument {
  const sheet = worksheet.getSheet?.()
  const rowHeightPt = (row: number): number =>
    sheet && !sheet.getRowVisible(row) ? 0 : finitePt(worksheet.getRowHeight(row), 20) * 0.75
  const columnWidthPt = (column: number): number =>
    sheet && !sheet.getColVisible(column)
      ? 0
      : finitePt(worksheet.getColumnWidth(column), 64) * 0.75
  const areas =
    options.selection !== undefined && options.selection !== null
      ? [parseArea(options.selection)]
      : setup.printAreas.length > 0
        ? setup.printAreas.map(parseArea)
        : [
            usedArea(worksheet, visuals.visuals, {
              rowHeightPt,
              columnWidthPt,
              measureTextPt: options.measureTextPt,
            }),
          ]
  const titleRows = setup.printTitles ? parseTitleRows(setup.printTitles) : null
  const titleColumns = setup.printTitleColumns ? parseTitleColumns(setup.printTitleColumns) : null
  const headings = setup.printHeadings
  const gridlines = setup.printGridlines

  let totalCells = 0
  for (const area of areas) {
    const rows = area.endRow - area.startRow + 1
    const columns = area.endColumn - area.startColumn + 1
    if (rows < 1 || columns < 1) throw new PrintError(t('appPrintNothing'))
    totalCells += rows * columns
  }
  if (totalCells > MAX_PRINT_CELLS) throw new PrintError(t('appPrintTooLarge'))

  const headingWidthPt = headings ? HEADING_COLUMN_WIDTH_PT : 0
  const headingHeightPt = headings ? HEADING_ROW_HEIGHT_PT : 0
  const titleRowsHeightPt = spanTotal(titleRows, rowHeightPt)
  const titleColumnsWidthPt = spanTotal(titleColumns, columnWidthPt)

  const paper = paperGeometry(setup.paperSize, setup.orientation)
  const margins = setup.margins
  const printableWidthPt = Math.max((paper.widthIn - margins.left - margins.right) * 72, 1)
  const printableHeightPt = Math.max((paper.heightIn - margins.top - margins.bottom) * 72, 1)

  const baseInput = {
    areas,
    rowHeightPt,
    columnWidthPt,
    titleRows,
    titleColumns,
    headingWidthPt,
    headingHeightPt,
  }
  const areaHeights: PrintAreaHeights[] = []
  let contentWidthPt = 0
  for (const area of areas) {
    const rows = bodyRows(area, baseInput)
    const columns = bodyColumns(area, baseInput)
    areaHeights.push({
      repeatedHeightPt: headingHeightPt + titleRowsHeightPt,
      rowHeightsPt: rows.map(rowHeightPt),
    })
    contentWidthPt = Math.max(
      contentWidthPt,
      headingWidthPt + titleColumnsWidthPt + columns.reduce((sum, c) => sum + columnWidthPt(c), 0),
    )
  }
  const scale = setup.fitToPage
    ? fitToPageScale({
        printableWidthPt,
        printableHeightPt,
        fitToWidth: setup.fitToWidth,
        fitToHeight: setup.fitToHeight,
        contentWidthPt,
        areas: areaHeights,
      })
    : clamp(setup.scale / 100, MIN_PRINT_SCALE, MAX_PRINT_SCALE)

  // Excel ignores manual breaks while fit-to-page decides the scale.
  const breaks = setup.fitToPage ? null : options.breaks
  const plan: PaginationInput = {
    ...baseInput,
    rowBreaks: breaks?.rowBreaks ?? [],
    colBreaks: breaks?.colBreaks ?? [],
    pageWidthPt: printableWidthPt / scale,
    pageHeightPt: printableHeightPt / scale,
  }
  const pages = planPrintPages(plan)

  // Cell values are read per page, when its body is built (genoffice#2788):
  // printing one page of a long sheet no longer reads the whole print area.
  const areaData = areas.map((area) => {
    return {
      area,
      // Repeated titles print with their merges even when they sit outside
      // the print area.
      merges: mergeMaps(worksheet, {
        startRow: Math.min(area.startRow, titleRows?.start ?? area.startRow),
        endRow: Math.max(area.endRow, titleRows?.end ?? area.endRow),
        startColumn: Math.min(area.startColumn, titleColumns?.start ?? area.startColumn),
        endColumn: Math.max(area.endColumn, titleColumns?.end ?? area.endColumn),
      }),
      rowOffset: offsets(bodyRows(area, plan), rowHeightPt),
      columnOffset: offsets(bodyColumns(area, plan), columnWidthPt),
    }
  })

  /// The body cells of one page, read in one range: the page's rows and
  /// columns of its print area. Repeated titles outside it are read per cell.
  interface PageValues {
    readonly page: PrintPage
    readonly display: string[][]
    readonly raw: unknown[][]
  }
  const pageValues = (page: PrintPage): PageValues => {
    const grid = worksheet.getRange(
      page.rowStart,
      page.colStart,
      page.rowEnd - page.rowStart + 1,
      page.colEnd - page.colStart + 1,
    )
    return { page, display: grid.getDisplayValues(), raw: grid.getValues() }
  }
  const inPage = (values: PageValues, row: number, column: number): boolean =>
    row >= values.page.rowStart &&
    row <= values.page.rowEnd &&
    column >= values.page.colStart &&
    column <= values.page.colEnd
  const inArea = (area: PrintArea, row: number, column: number): boolean =>
    row >= area.startRow &&
    row <= area.endRow &&
    column >= area.startColumn &&
    column <= area.endColumn
  const displayAt = (values: PageValues, row: number, column: number): string =>
    inPage(values, row, column)
      ? (values.display[row - values.page.rowStart]?.[column - values.page.colStart] ?? '')
      : cellDisplay(worksheet, row, column)
  /// raw values drive number alignment inside the print area, titles there included
  const rawAt = (
    data: (typeof areaData)[number],
    values: PageValues,
    row: number,
    column: number,
  ): unknown => {
    if (inPage(values, row, column)) {
      return values.raw[row - values.page.rowStart]?.[column - values.page.colStart]
    }
    if (!inArea(data.area, row, column)) return undefined
    return worksheet.getRange(row, column, 1, 1).getValues()[0]?.[0]
  }

  const styleAt = (row: number, column: number): PrintCellStyle | null =>
    worksheet.getRange(row, column).getCellStyleData()
  const stored = sheet?.getCellMatrix?.()
  /// First and last column of the row that hold anything; undefined when
  /// the stored cells cannot be read, null for an empty row.
  const contentSpan = (row: number): { first: number; last: number } | null | undefined => {
    if (!stored) return undefined
    const cells = stored.getRow(row)
    let first = Infinity
    let last = -1
    for (const key in cells) {
      if (!holdsContent(cells[key as unknown as number])) continue
      const column = Number(key)
      if (column < first) first = column
      if (column > last) last = column
    }
    return last < 0 ? null : { first, last }
  }
  const emptyAt = (row: number, column: number): boolean =>
    (stored !== undefined && !holdsContent(stored.getRow(row)?.[column])) ||
    cellDisplay(worksheet, row, column) === ''
  /// Each shared edge has one owner: the upper/left cell paints it unless
  /// only the lower/right neighbour declares a border there. Page edges are
  /// painted by the cell at the edge; the heading strip supplies the outer
  /// top/left of the first row/column.
  /// How far a cell's text may run past its own width, in points.
  interface TextOverflow {
    readonly ownPt: number
    readonly leftPt: number
    readonly rightPt: number
  }
  interface Neighbours {
    readonly above: number | null
    readonly below: number | null
    readonly leftOf: number | null
    readonly rightOf: number | null
  }
  const cell = (
    data: (typeof areaData)[number],
    values: PageValues,
    row: number,
    column: number,
    span: string,
    heightPt: number,
    near: Neighbours,
    overflow?: TextOverflow,
    mergeEnd?: { readonly row: number; readonly column: number },
    carried = '',
  ): string => {
    const own = styleAt(row, column)
    // a merge keeps its far borders on the cells along its right and bottom
    // sides, not on the anchor
    const style =
      mergeEnd && (mergeEnd.row !== row || mergeEnd.column !== column)
        ? {
            ...own,
            bd: {
              ...own?.bd,
              r: borderEdge(styleAt(row, mergeEnd.column), 'r') ?? own?.bd?.r ?? null,
              b: borderEdge(styleAt(mergeEnd.row, column), 'b') ?? own?.bd?.b ?? null,
            },
          }
        : own
    const text = displayAt(values, row, column)
    // wrapped text taller than its row keeps its first lines, as in Excel
    const align =
      style?.vt === 1
        ? 'flex-start'
        : style?.vt === 2
          ? 'center'
          : style?.tb === 3
            ? 'safe flex-end'
            : 'flex-end'
    const custom = (r: number | null, c: number | null, edge: 't' | 'b' | 'l' | 'r'): boolean =>
      r !== null && c !== null && borderEdge(styleAt(r, c), edge) !== undefined
    const edges = {
      top:
        borderEdge(style, 't') !== undefined
          ? near.above === null || !custom(near.above, column, 'b')
          : gridlines && near.above === null && !headings,
      left:
        borderEdge(style, 'l') !== undefined
          ? near.leftOf === null || !custom(row, near.leftOf, 'r')
          : gridlines && near.leftOf === null && !headings,
      bottom:
        borderEdge(style, 'b') !== undefined || (gridlines && !custom(near.below, column, 't')),
      right: borderEdge(style, 'r') !== undefined || (gridlines && !custom(row, near.rightOf, 'l')),
    }
    // text running over the empty cells beside it: the box widens over them
    // and the cell lets it out, clipped at the first cell that holds a value
    const spill = overflow
      ? `;width:${round(overflow.ownPt + overflow.leftPt + overflow.rightPt)}pt` +
        (overflow.leftPt > 0 ? `;margin-left:-${round(overflow.leftPt)}pt` : '')
      : ''
    const raw = rawAt(data, values, row, column)
    const css = cellCss(style, raw, gridlines, edges)
    // right-aligned text too long for its box keeps its end, as in Excel: a
    // line longer than its block would run out to the right instead
    const fromRight = style?.ht === 3 && style.tb !== 3 && typeof raw === 'string'
    return (
      `<td${span} style="${css}${overflow || carried ? ';overflow:visible' : ''}">` +
      carried +
      // data-rc names the cell for Page Layout's clicks; print and PDF ignore it
      `<div class="c" data-rc="${row}:${column}" style="height:${round(heightPt)}pt;align-items:${align}${spill}${fromRight ? ';justify-content:flex-end' : ''}">` +
      `<span${fromRight ? ' style="flex:none;width:auto"' : ''}>${escapeHtml(text)}</span></div></td>`
    )
  }

  if (pages.some((page) => !areaData[page.area])) throw new PrintError(t('appPrintNothing'))
  /// One page's table and overlays, built only when the page is printed or
  /// previewed: a selection of pages builds just those (genoffice#2788).
  const pageBody = (page: PrintPage): string => {
    const data = areaData[page.area]!
    const values = pageValues(page)
    const pageRows = bodyRows({ ...data.area, startRow: page.rowStart, endRow: page.rowEnd }, plan)
    const pageColumns = bodyColumns(
      { ...data.area, startColumn: page.colStart, endColumn: page.colEnd },
      plan,
    )
    const titleRowList = titleRows ? spanIndices(titleRows).filter((r) => rowHeightPt(r) > 0) : []
    const titleColumnList = titleColumns
      ? spanIndices(titleColumns).filter((c) => columnWidthPt(c) > 0)
      : []
    const allColumns = [...titleColumnList, ...pageColumns]
    const printedColumns = new Set(allColumns)
    const firstBody = titleColumnList.length
    /// The text cell beside the page whose text runs on into it: the first
    /// cell that holds anything on that side, when it is text aligned to
    /// run this way. `gapPt` is the empty stretch between it and the page.
    const textBeside = (row: number, step: 1 | -1) => {
      let gapPt = 0
      for (
        let c = (step === -1 ? page.colStart : page.colEnd) + step;
        c >= data.area.startColumn && c <= data.area.endColumn;
        c += step
      ) {
        const key = `${row}:${c}`
        if (data.merges.covered.has(key) || data.merges.anchors.has(key)) return null
        if (titleColumns && c >= titleColumns.start && c <= titleColumns.end) return null
        if (emptyAt(row, c)) {
          gapPt += columnWidthPt(c)
          continue
        }
        const ownPt = columnWidthPt(c)
        if (ownPt <= 0) return null
        const raw = worksheet.getRange(row, c, 1, 1).getValues()[0]?.[0]
        if (typeof raw !== 'string' || raw === '') return null
        const style = styleAt(row, c)
        if (style?.tb === 2 || style?.tb === 3) return null
        const ht = printAlign(style)
        if (step === -1 ? ht === 2 || ht === 3 : ht !== 3) return null
        return { text: cellDisplay(worksheet, row, c), style, ownPt, gapPt }
      }
      return null
    }
    const printedRows = [...titleRowList, ...pageRows]

    const colgroup =
      `<colgroup>${headings ? `<col style="width:${HEADING_COLUMN_WIDTH_PT}pt">` : ''}` +
      allColumns.map((c) => `<col style="width:${round(columnWidthPt(c))}pt">`).join('') +
      `</colgroup>`

    // Merges span within their table section: title rows stay in the head,
    // body rows in the body; columns span every printed column.
    const rowHtml = (row: number, sectionRows: readonly number[], position: number): string => {
      const heightPt = rowHeightPt(row)
      const cells: string[] = []
      if (headings) cells.push(`<th class="hd hd-left">${row + 1}</th>`)
      const inSection = new Set(sectionRows)
      const above = printedRows[position - 1] ?? null
      const rowAfter = (last: number): number | null =>
        printedRows[printedRows.indexOf(last) + 1] ?? null
      const columnAfter = (last: number): number | null =>
        allColumns[allColumns.indexOf(last) + 1] ?? null
      // Excel prints a text value over the empty cells beside it (left-aligned
      // text to the right, right-aligned to the left, centred to both sides)
      // up to the first cell that holds a value; numbers, wrapped or clipped
      // text and merged cells keep to their own box
      const blank = allColumns.map((c) => {
        const k = `${row}:${c}`
        return (
          !data.merges.covered.has(k) &&
          !data.merges.anchors.has(k) &&
          displayAt(values, row, c) === ''
        )
      })
      const runOfBlanks = (from: number, step: 1 | -1): number => {
        let width = 0
        for (let i = from + step; i >= 0 && i < allColumns.length && blank[i]; i += step) {
          width += columnWidthPt(allColumns[i] as number)
        }
        return width
      }
      const overflowAt = (column: number, index: number): TextOverflow | undefined => {
        if (blank[index]) return undefined
        const raw = rawAt(data, values, row, column)
        const style = styleAt(row, column)
        const ownPt = columnWidthPt(column)
        if (isCenterAcross(style)) {
          // Center Across Selection: whatever the value, the box is the run
          // of blank cells after it that carry the alignment too
          const end = centerAcrossRunEnd(
            index,
            allColumns.length - 1,
            (next) => blank[next] === true && isCenterAcross(styleAt(row, allColumns[next]!)),
          )
          let across = 0
          for (let i = index + 1; i <= end; i += 1) across += columnWidthPt(allColumns[i]!)
          if (across > 0) return { ownPt, leftPt: 0, rightPt: across }
        }
        if (typeof raw !== 'string' || raw === '') return undefined
        if (style?.tb === 2 || style?.tb === 3) return undefined
        const right = runOfBlanks(index, 1)
        const left = runOfBlanks(index, -1)
        const ht = printAlign(style)
        const reach =
          ht === 3
            ? { leftPt: left, rightPt: 0 }
            : ht === 2
              ? { leftPt: Math.min(left, right), rightPt: Math.min(left, right) }
              : { leftPt: 0, rightPt: right }
        return reach.leftPt > 0 || reach.rightPt > 0 ? { ownPt, ...reach } : undefined
      }
      // A text that starts on the page beside this one runs on over the
      // empty cells here: Excel splits it at the page edge. Centred text
      // stays cut there.
      const carried = new Map<number, string>()
      const carry = (step: 1 | -1): void => {
        const edge = step === -1 ? firstBody : allColumns.length - 1
        if (pageColumns.length === 0 || !blank[edge]) return
        const outer = step === -1 ? page.colStart : page.colEnd
        if (outer === (step === -1 ? data.area.startColumn : data.area.endColumn)) return
        const held = contentSpan(row)
        if (held === null) return
        if (held && (step === -1 ? held.first >= outer : held.last <= outer)) return
        const beside = textBeside(row, step)
        if (!beside) return
        // from the far end of the text's own box to the page edge
        const offPt = beside.gapPt + beside.ownPt - 2
        if (
          options.measureTextPt &&
          options.measureTextPt(beside.text, printFont(beside.style)) <= offPt
        )
          return
        let runPt = 0
        let first = edge
        for (let i = edge; i >= firstBody && i < allColumns.length && blank[i]; i -= step) {
          runPt += columnWidthPt(allColumns[i] as number)
          first = Math.min(first, i)
        }
        const vertical =
          beside.style?.vt === 1 ? 'flex-start' : beside.style?.vt === 2 ? 'center' : 'flex-end'
        const css = [
          'position:absolute;pointer-events:none;padding:0;white-space:pre',
          `height:${round(heightPt)}pt;width:${round(runPt)}pt;align-items:${vertical}`,
          `justify-content:${step === -1 ? 'flex-start' : 'flex-end'}`,
          // every font property, or the empty cell it lands in would lend its own
          `font:${printFont(beside.style)};line-height:1.2`,
          `color:${beside.style?.cl?.rgb ? cssColor(beside.style.cl.rgb) : '#000'}`,
          ...textDecorationRules(beside.style),
        ].join(';')
        const box =
          `<div class="c" style="${css}">` +
          `<span style="flex:none;width:auto;margin-${step === -1 ? 'left' : 'right'}:-${round(offPt)}pt">` +
          `${escapeHtml(beside.text)}</span></div>`
        carried.set(first, (carried.get(first) ?? '') + box)
      }
      carry(-1)
      carry(1)
      allColumns.forEach((column, index) => {
        const key = `${row}:${column}`
        const near = {
          above,
          below: rowAfter(row),
          leftOf: allColumns[index - 1] ?? null,
          rightOf: columnAfter(column),
        }
        const coveredBy = data.merges.covered.get(key)
        if (coveredBy !== undefined) {
          const [anchorRow, anchorColumn] = coveredBy
          if (inSection.has(anchorRow) && printedColumns.has(anchorColumn)) return
          cells.push(cell(data, values, row, column, '', heightPt, near))
          return
        }
        const anchor = data.merges.anchors.get(key)
        if (anchor) {
          const spannedRows = sectionRows.filter((r) => r >= row && r < row + anchor.rows)
          const spannedColumns = allColumns.filter(
            (c) => c >= column && c < column + anchor.columns,
          )
          const spanned = spannedRows.reduce((sum, r) => sum + rowHeightPt(r), 0)
          const lastRow = spannedRows[spannedRows.length - 1] ?? row
          const lastColumn = spannedColumns[spannedColumns.length - 1] ?? column
          cells.push(
            cell(
              data,
              values,
              row,
              column,
              ` rowspan="${spannedRows.length}" colspan="${spannedColumns.length}"`,
              spanned,
              { ...near, below: rowAfter(lastRow), rightOf: columnAfter(lastColumn) },
              undefined,
              {
                row: pastHidden(lastRow, row + anchor.rows, rowHeightPt),
                column: pastHidden(lastColumn, column + anchor.columns, columnWidthPt),
              },
            ),
          )
          return
        }
        cells.push(
          cell(
            data,
            values,
            row,
            column,
            '',
            heightPt,
            near,
            overflowAt(column, index),
            undefined,
            carried.get(index),
          ),
        )
      })
      return `<tr style="height:${round(heightPt)}pt">${cells.join('')}</tr>`
    }

    const headingRow: string[] = []
    if (headings) {
      headingRow.push(
        `<tr style="height:${HEADING_ROW_HEIGHT_PT}pt"><th class="hd hd-top hd-left"></th>` +
          allColumns.map((c) => `<th class="hd hd-top">${columnLabel(c)}</th>`).join('') +
          `</tr>`,
      )
    }
    const head = headingRow.concat(
      titleRowList.map((row, index) => rowHtml(row, titleRowList, index)),
    )
    const body = pageRows.map((row, index) => rowHtml(row, pageRows, titleRowList.length + index))

    const originLeft = headingWidthPt + titleColumnsWidthPt
    const originTop = headingHeightPt + titleRowsHeightPt
    const bodyWidthPt = pageColumns.reduce((sum, c) => sum + columnWidthPt(c), 0)
    const bodyHeightPt = pageRows.reduce((sum, r) => sum + rowHeightPt(r), 0)
    const pageLeft = data.columnOffset.get(page.colStart) ?? 0
    const pageTop = data.rowOffset.get(page.rowStart) ?? 0
    const overlays = visuals.visuals
      .map((visual) => {
        const left = data.columnOffset.get(visual.fromColumn)
        const top = data.rowOffset.get(visual.fromRow)
        if (left === undefined || top === undefined) return ''
        const x = left - pageLeft + finitePt(visual.offsetXPx, 0) * 0.75
        const y = top - pageTop + finitePt(visual.offsetYPx, 0) * 0.75
        const widthPx = finitePt(visual.widthPx, 1)
        const heightPx = finitePt(visual.heightPx, 1)
        if (
          x >= bodyWidthPt ||
          y >= bodyHeightPt ||
          x + widthPx * 0.75 <= 0 ||
          y + heightPx * 0.75 <= 0
        )
          return ''
        return visualOverlayHtml(visual, x, y, widthPx, heightPx)
      })
      .join('')
    const overlayLayer = overlays
      ? `<div class="ov" style="left:${round(originLeft)}pt;top:${round(originTop)}pt;width:${round(bodyWidthPt)}pt;height:${round(bodyHeightPt)}pt">${overlays}</div>`
      : ''
    // table-layout:fixed is ignored while the table's width is auto (CSS 2.1
    // §17.5.2): without an explicit width Chromium falls back to content-based
    // auto layout and the colgroup's saved column widths are lost (text-bearing
    // columns inflate, empty ones shrink). The width is the colgroup sum.
    const tableWidthPt = round(originLeft + bodyWidthPt)
    const table = `<table style="width:${tableWidthPt}pt">${colgroup}<thead>${head.join('')}</thead><tbody>${body.join('')}</tbody></table>`
    return table + overlayLayer
  }

  const records: SheetPrintPageRecord[] = pages.map((page) => {
    let body: string | undefined
    return {
      page,
      get body() {
        body ??= pageBody(page)
        return body
      },
    }
  })

  return {
    sheetName,
    fileName,
    paper,
    margins,
    scale,
    headerFooterScale: setup.headerFooterScaleWithDoc ? scale : 1,
    pictures,
    headerFooter: {
      odd: { header: setup.header, footer: setup.footer },
      first: setup.firstPage,
      even: setup.evenPages,
    },
    css: visuals.css,
    pages: records,
    now: options.now ?? new Date(),
  }
}

export interface AssembledPrintJob {
  readonly html: string
  /// Index into `documents` for each emitted page.
  readonly pages: readonly { readonly document: number; readonly page: number }[]
}

/// The full print document: pages numbered across every sheet (&P/&N), each
/// page a paper-sized box with its header/footer; `include` keeps a subset
/// of the job's pages (page numbers still count the whole job, like Excel).
export function assemblePrintHtml(
  documents: readonly SheetPrintDocument[],
  include?: (jobPage: number) => boolean,
): AssembledPrintJob {
  const total = documents.reduce((sum, document) => sum + document.pages.length, 0)
  const paperClasses = new Map<string, string>()
  const pageRules: string[] = []
  const pages: string[] = []
  const emitted: { document: number; page: number }[] = []
  let jobPage = 0
  documents.forEach((document, documentIndex) => {
    const paperKey = `${document.paper.widthIn}x${document.paper.heightIn}`
    let paperClass = paperClasses.get(paperKey)
    if (paperClass === undefined) {
      paperClass = `p${paperClasses.size}`
      paperClasses.set(paperKey, paperClass)
      pageRules.push(
        `@page ${paperClass} { size: ${document.paper.widthIn}in ${document.paper.heightIn}in; margin: 0; }` +
          ` .${paperClass} { page: ${paperClass}; }`,
      )
    }
    document.pages.forEach((record, pageIndex) => {
      jobPage += 1
      if (include && !include(jobPage)) return
      emitted.push({ document: documentIndex, page: pageIndex })
      pages.push(
        pageHtml(
          document,
          record,
          jobPage,
          total,
          paperClass as string,
          pageVariant(document.headerFooter, pageIndex, jobPage),
        ),
      )
    })
  })
  const css = [...new Set(documents.map((document) => document.css).filter(Boolean))].join('\n')
  const lang = getLang()
  const html =
    `<!doctype html><html lang="${htmlLang(lang)}"><head><meta charset="utf-8"><style>
@page { margin: 0; }
* { box-sizing: border-box; }
html, body { margin: 0; padding: 0; background: #fff; }
body { font-family: Calibri, 'Helvetica Neue', Arial, ${printCjkFonts(lang)}, sans-serif; }
.page { position: relative; overflow: hidden; background: #fff; break-after: page; }
.page:last-child { break-after: auto; }
.content { position: absolute; overflow: hidden; }
.hf { position: absolute; display: flex; color: #000; }
.hf span { flex: 1; min-width: 0; white-space: pre-wrap; }
.hf img { vertical-align: bottom; }
table { border-collapse: separate; border-spacing: 0; table-layout: fixed; }
td, th { padding: 0; border: 0; overflow: hidden; font-size: 11pt; vertical-align: bottom; }
td .c { display: flex; overflow: hidden; padding: 0 2pt; line-height: 1.2; }
td .c > span { width: 100%; }
th.hd { background: #f1f1f1; color: #444; font-size: 8.5pt; font-weight: 400;
  text-align: center; vertical-align: middle;
  box-shadow: inset -0.75pt 0 0 #b7b7b7, inset 0 -0.75pt 0 #b7b7b7; }
th.hd-top { box-shadow: inset -0.75pt 0 0 #b7b7b7, inset 0 -0.75pt 0 #b7b7b7, inset 0 0.75pt 0 #b7b7b7; }
th.hd-left { box-shadow: inset -0.75pt 0 0 #b7b7b7, inset 0 -0.75pt 0 #b7b7b7, inset 0.75pt 0 0 #b7b7b7; }
th.hd-top.hd-left { box-shadow: inset -0.75pt 0 0 #b7b7b7, inset 0 -0.75pt 0 #b7b7b7,
  inset 0 0.75pt 0 #b7b7b7, inset 0.75pt 0 0 #b7b7b7; }
.ov { position: absolute; overflow: hidden; }
.pv { position: absolute; overflow: hidden; }
.xlsx-print-visual { display: block; width: 100%; height: 100%; }
${pageRules.join('\n')}
</style>${css ? `<style>${css}</style>` : ''}</head><body>` +
    pages.join('') +
    `</body></html>`
  return { html, pages: emitted }
}

/// differentFirst is the sheet's first page; differentOddEven follows the
/// job-wide page number (the one &P prints).
export function pageVariant(
  headerFooter: SheetHeaderFooter,
  sheetPageIndex: number,
  jobPage: number,
): PageVariant {
  if (sheetPageIndex === 0 && headerFooter.first !== null) return 'first'
  if (jobPage % 2 === 0 && headerFooter.even !== null) return 'even'
  return 'odd'
}

function pageHtml(
  document: SheetPrintDocument,
  record: SheetPrintPageRecord,
  page: number,
  total: number,
  paperClass: string,
  variant: PageVariant,
): string {
  const { paper, margins } = document
  const pair =
    variant === 'first'
      ? (document.headerFooter.first ?? document.headerFooter.odd)
      : variant === 'even'
        ? (document.headerFooter.even ?? document.headerFooter.odd)
        : document.headerFooter.odd
  const fields = {
    page,
    total,
    date: document.now,
    fileName: document.fileName,
    sheetName: document.sheetName,
  }
  const header = pair.header
    ? headerFooterHtml(
        pair.header,
        'header',
        document,
        fields,
        sectionPictures(document.pictures, 'header', variant),
      )
    : ''
  const footer = pair.footer
    ? headerFooterHtml(
        pair.footer,
        'footer',
        document,
        fields,
        sectionPictures(document.pictures, 'footer', variant),
      )
    : ''
  const contentWidthIn = Math.max(paper.widthIn - margins.left - margins.right, 0.01)
  const contentHeightIn = Math.max(paper.heightIn - margins.top - margins.bottom, 0.01)
  return (
    `<div class="page ${paperClass}" style="width:${paper.widthIn}in;height:${paper.heightIn}in">` +
    header +
    `<div class="content" style="left:${round(margins.left)}in;top:${round(margins.top)}in;` +
    `width:${round(contentWidthIn)}in;height:${round(contentHeightIn)}in">` +
    `<div style="zoom:${round4(document.scale)};position:relative">${record.body}</div></div>` +
    footer +
    `</div>`
  )
}

/// The `&G` pictures of one header or footer's three sections, for one page
/// variant (VML slot ids: LH/CH/RH, LF/CF/RF, plus EVEN/FIRST).
export function sectionPictures(
  pictures: HeaderFooterPictures,
  kind: 'header' | 'footer',
  variant: PageVariant,
): SectionPictures {
  const suffix = variant === 'odd' ? '' : variant.toUpperCase()
  const slot = (section: 'L' | 'C' | 'R') =>
    pictures.get(`${section}${kind === 'header' ? 'H' : 'F'}${suffix}`)
  const left = slot('L')
  const center = slot('C')
  const right = slot('R')
  return {
    ...(left === undefined ? {} : { left }),
    ...(center === undefined ? {} : { center }),
    ...(right === undefined ? {} : { right }),
  }
}

const PICTURE_MARK = '￼'

/// One left/center/right header or footer inside the page: Excel offsets it
/// from the paper edge by the header/footer margin and spans the side
/// margins; the text and pictures follow the print scale (scaleWithDoc).
export function headerFooterHtml(
  parts: HeaderFooterParts,
  kind: 'header' | 'footer',
  document: Pick<SheetPrintDocument, 'margins' | 'headerFooterScale'>,
  fields: { page: number; total: number; date: Date; fileName: string; sheetName: string },
  pictures: SectionPictures = {},
): string {
  const sections = [parts.left ?? '', parts.center ?? '', parts.right ?? '']
  if (sections.every((text) => text === '')) return ''
  const sectionPicture = [pictures.left, pictures.center, pictures.right]
  const scale = document.headerFooterScale
  const rendered = sections.map((text, index) =>
    renderHeaderFooterSection(text, fields, sectionPicture[index], scale),
  )
  const { margins } = document
  const edge =
    kind === 'header' ? `top:${round(margins.header)}in` : `bottom:${round(margins.footer)}in`
  return (
    `<div class="hf" style="left:${round(margins.left)}in;right:${round(margins.right)}in;${edge};` +
    `font-size:${round(HEADER_FOOTER_FONT_SIZE_PT * scale)}pt">` +
    `<span>${rendered[0]}</span>` +
    `<span style="text-align:center">${rendered[1]}</span>` +
    `<span style="text-align:right">${rendered[2]}</span></div>`
  )
}

/// Field codes resolved for this page, escaped, with `&G` replaced by the
/// section's picture (nothing when the slot has none, like Excel).
export function renderHeaderFooterSection(
  text: string,
  fields: { page: number; total: number; date: Date; fileName: string; sheetName: string },
  picture?: HeaderFooterPictureImage,
  scale = 1,
): string {
  const expanded = expandHeaderFooterCodes(text, {
    ...fields,
    picture: picture ? PICTURE_MARK : '',
  })
  return expanded
    .split(PICTURE_MARK)
    .map(escapeHtml)
    .join(picture ? pictureHtml(picture, scale) : '')
}

/// The picture at its declared size times the print scale (points → CSS px
/// at 96/72). The data URL is built from a validated media type and base64
/// payload; escaping it anyway keeps the attribute closed no matter what.
function pictureHtml(picture: HeaderFooterPictureImage, scale: number): string {
  const width = round((picture.widthPt * scale * 96) / 72)
  const height = round((picture.heightPt * scale * 96) / 72)
  return `<img src="${escapeAttribute(picture.dataUrl)}" style="width:${width}px;height:${height}px">`
}

/// The export/print request for a job: the paper of the first sheet seeds
/// the dialog, the pages carry their own size via @page rules.
/// HTML one export request carries at most: well under the IPC cap
/// (workbookExportPdfRequestSchema html), with room for the page frames,
/// header/footer and stylesheet around the page bodies.
export const MAX_EXPORT_PART_CHARS = 8_000_000

/// The job as consecutive export requests, each under `maxChars` of page
/// HTML: one request when the whole job fits, as before; otherwise runs of
/// whole pages (a page is never split, and page numbers still count the
/// whole job). The main process joins the parts' PDFs in order.
export function printRequestParts(
  documents: readonly SheetPrintDocument[],
  fileName: string,
  maxChars = MAX_EXPORT_PART_CHARS,
  include: (jobPage: number) => boolean = () => true,
): WorkbookExportPdfRequest[] {
  // the pages the job prints, by their number in the whole job
  let jobPage = 0
  const sizes = documents
    .flatMap((document) =>
      document.pages.map((record, pageIndex) => {
        jobPage += 1
        const variant = pageVariant(document.headerFooter, pageIndex, jobPage)
        return {
          page: jobPage,
          size: record.body.length + PAGE_FRAME_CHARS + pictureChars(document.pictures, variant),
        }
      }),
    )
    .filter(({ page }) => include(page))
  const total = sizes.reduce((sum, { size }) => sum + size, 0)
  if (total <= maxChars) return [printRequest(documents, fileName, include)]
  const ranges: Array<readonly [number, number]> = []
  let start = sizes[0]?.page ?? 1
  let last = start
  let filled = 0
  for (const { page, size } of sizes) {
    if (filled > 0 && filled + size > maxChars) {
      ranges.push([start, last])
      start = page
      filled = 0
    }
    filled += size
    last = page
  }
  ranges.push([start, last])
  return ranges.map(([first, end]) =>
    printRequest(documents, fileName, (page) => page >= first && page <= end && include(page)),
  )
}

/// The job as the one request the system print takes. Printing has no parts to
/// join, so a job past the request cap is refused as too large.
export function wholePrintRequest(
  documents: readonly SheetPrintDocument[],
  fileName: string,
  include?: (jobPage: number) => boolean,
): WorkbookExportPdfRequest {
  const request = printRequest(documents, fileName, include)
  if (request.html.length > MAX_PRINT_HTML_CHARS) throw new PrintError(t('appPrintTooLarge'))
  return request
}

/// The header and footer pictures a page of this variant carries: each is
/// written into every page that shows it, as a data URL.
function pictureChars(pictures: HeaderFooterPictures, variant: PageVariant): number {
  let chars = 0
  for (const kind of ['header', 'footer'] as const) {
    for (const picture of Object.values(sectionPictures(pictures, kind, variant))) {
      chars += picture?.dataUrl.length ?? 0
    }
  }
  return chars
}

/// A page's markup beyond its body (pageHtml's frame and header/footer text).
const PAGE_FRAME_CHARS = 2_000

export function printRequest(
  documents: readonly SheetPrintDocument[],
  fileName: string,
  include?: (jobPage: number) => boolean,
): WorkbookExportPdfRequest {
  const job = assemblePrintHtml(documents, include)
  if (job.pages.length === 0) throw new PrintError(t('appPrintNothing'))
  const first = documents[job.pages[0]?.document ?? 0] ?? documents[0]
  const paper = first?.paper ?? paperGeometry(9, 'portrait')
  return {
    fileName,
    html: job.html,
    landscape: paper.landscape,
    pageSize: paper.pageSize,
    margins: { top: 0, bottom: 0, left: 0, right: 0 },
    scale: 1,
  }
}

/// Single-sheet export (headless CLI path and File → Export PDF).
export function buildSheetPrintPayload(
  worksheet: PrintWorksheet,
  setup: EffectivePageSetup,
  fileName: string,
  sheetName: string,
  pictures: HeaderFooterPictures = new Map(),
  visuals: PrintVisualSnapshot = { visuals: [], css: '' },
  options: SheetPrintOptions = {},
): WorkbookExportPdfRequest {
  const baseName = fileName.replace(/\.pdf$/, '')
  return printRequest(
    [layoutSheetPrint(worksheet, setup, baseName, sheetName, pictures, visuals, options)],
    fileName,
  )
}

/// Excel's default print range covers the cells, the drawings over them, and
/// the columns a text runs into past the last used one.
function usedArea(
  worksheet: PrintWorksheet,
  visuals: readonly PrintVisual[],
  text: TextReachInput,
): PrintArea {
  const endRow = Math.max(worksheet.getLastRow(), 0, ...visuals.map((visual) => visual.toRow))
  const lastColumn = Math.max(worksheet.getLastColumn(), 0)
  const reach = textReachColumn(worksheet, endRow, lastColumn, text)
  return {
    startRow: 0,
    startColumn: 0,
    endRow,
    endColumn: Math.max(
      (endRow + 1) * (reach + 1) > MAX_PRINT_CELLS ? lastColumn : reach,
      ...visuals.map((visual) => visual.toColumn),
    ),
  }
}

interface TextReachInput {
  readonly rowHeightPt: (row: number) => number
  readonly columnWidthPt: (column: number) => number
  readonly measureTextPt: SheetPrintOptions['measureTextPt']
}

/// The last column that the text of a row's last cell reaches. Only that
/// cell has nothing after it to stop its text.
function textReachColumn(
  worksheet: PrintWorksheet,
  endRow: number,
  lastColumn: number,
  { rowHeightPt, columnWidthPt, measureTextPt }: TextReachInput,
): number {
  const sheet = worksheet.getSheet?.()
  const stored = sheet?.getCellMatrix?.()
  if (!measureTextPt || !sheet || !stored) return lastColumn
  // the layout refuses a range this large whatever its width
  if ((endRow + 1) * (lastColumn + 1) > MAX_PRINT_CELLS) return lastColumn
  const maxColumn = (sheet.getMaxColumns?.() ?? lastColumn + 1) - 1
  let merges: ReturnType<PrintWorksheet['getMergedRanges']> | undefined
  const widths = new Map<number, number>()
  // font size by style id: tells a text too short to leave its cell without
  // asking the facade for each row
  const sizes = new Map<string, number>()
  let reach = lastColumn
  const lastRow = worksheet.getLastRow()
  for (let row = 0; row <= lastRow; row += 1) {
    const cells = stored.getRow(row)
    if (!cells) continue
    let column = -1
    for (const key in cells) {
      const index = Number(key)
      if (index > column && holdsContent(cells[index])) column = index
    }
    const cell = cells[column]
    if (!cell || typeof cell.v === 'number' || typeof cell.v === 'boolean') continue
    let ownPt = widths.get(column)
    if (ownPt === undefined) widths.set(column, (ownPt = columnWidthPt(column)))
    if (ownPt <= 0) continue
    const styleId = typeof cell.s === 'string' ? cell.s : undefined
    const knownSize = styleId === undefined ? undefined : sizes.get(styleId)
    if (
      knownSize !== undefined &&
      typeof cell.v === 'string' &&
      !cell.p &&
      cell.v.length * knownSize * MAX_GLYPH_EM + 4 <= ownPt
    )
      continue
    const style = worksheet.getRange(row, column).getCellStyleData()
    if (styleId !== undefined) sizes.set(styleId, style?.fs ?? 11)
    if (style?.tb === 2 || style?.tb === 3 || style?.ht === 3) continue
    if (rowHeightPt(row) <= 0) continue
    const range = worksheet.getRange(row, column, 1, 1)
    const raw = range.getValues()[0]?.[0]
    if (typeof raw !== 'string' || raw === '') continue
    const display = range.getDisplayValues()[0]?.[0] ?? ''
    if (display.length * (style?.fs ?? 11) * MAX_GLYPH_EM + 4 <= ownPt) continue
    const widthPt = measureTextPt(display, printFont(style)) + 4
    let pastPt = printAlign(style) === 2 ? (widthPt - ownPt) / 2 : widthPt - ownPt
    if (pastPt <= 0) continue
    merges ??= worksheet.getMergedRanges()
    const merged = merges.some(
      (merge) =>
        row >= merge.getRow() &&
        row < merge.getRow() + merge.getHeight() &&
        column >= merge.getColumn() &&
        column < merge.getColumn() + merge.getWidth(),
    )
    if (merged) continue
    // hidden columns take none of the text and are not worth growing over
    let end = column
    for (let next = column + 1; pastPt > 0 && next <= maxColumn; next += 1) {
      const widthPt = columnWidthPt(next)
      if (widthPt <= 0) continue
      end = next
      pastPt -= widthPt
    }
    reach = Math.max(reach, end)
    if (reach >= maxColumn) break
  }
  return reach
}

/// No run of text is wider than this many ems a character: a text shorter
/// than its cell by this measure fits without being measured.
const MAX_GLYPH_EM = 1.5

/// The snapshot at its anchor. Columns are laid out at px × 0.75 pt, which
/// is one CSS px per sheet px, so the clone keeps its px box inside a box of
/// the same size stated in pt.
function visualOverlayHtml(
  visual: PrintVisual,
  leftPt: number,
  topPt: number,
  widthPx: number,
  heightPx: number,
): string {
  const style = `left:${round(leftPt)}pt;top:${round(topPt)}pt;width:${round(widthPx * 0.75)}pt;height:${round(heightPx * 0.75)}pt`
  const inner = `width:${round(widthPx)}px;height:${round(heightPx)}px`
  return `<div class="pv" style="${style}"><div style="${inner}">${visual.html}</div></div>`
}

function parseArea(area: string): PrintArea {
  const match = /^\$?([A-Za-z]{1,3})\$?(\d{1,7}):\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(area)
  if (!match) throw new PrintError(t('appPrintBadArea', { area }))
  const rows = [Number(match[2]) - 1, Number(match[4]) - 1]
  const columns = [columnIndex(match[1] ?? 'A'), columnIndex(match[3] ?? 'A')]
  return {
    startRow: Math.min(...rows),
    endRow: Math.max(...rows),
    startColumn: Math.min(...columns),
    endColumn: Math.max(...columns),
  }
}

function parseTitleRows(titles: string): IndexSpan {
  const match = /^(\d{1,7}):(\d{1,7})$/.exec(titles)
  if (!match) throw new PrintError(t('appPrintBadTitles', { titles }))
  const start = Number(match[1]) - 1
  const end = Number(match[2]) - 1
  if (end - start > 20) throw new PrintError(t('appPrintTitlesLimit'))
  return { start, end }
}

function parseTitleColumns(titles: string): IndexSpan {
  const match = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(titles)
  if (!match) throw new PrintError(t('appPrintBadTitles', { titles }))
  const start = columnIndex((match[1] ?? 'A').toUpperCase())
  const end = columnIndex((match[2] ?? 'A').toUpperCase())
  if (end - start > 20) throw new PrintError(t('appPrintTitlesLimit'))
  return { start, end }
}

function spanIndices(span: IndexSpan): number[] {
  return Array.from({ length: span.end - span.start + 1 }, (_, offset) => span.start + offset)
}

function spanTotal(span: IndexSpan | null, sizeOf: (index: number) => number): number {
  return span ? spanIndices(span).reduce((sum, index) => sum + sizeOf(index), 0) : 0
}

/// Running offset of each body row/column from the area's first one.
function offsets(
  indices: readonly number[],
  sizeOf: (index: number) => number,
): Map<number, number> {
  const result = new Map<number, number>()
  let position = 0
  for (const index of indices) {
    result.set(index, position)
    position += sizeOf(index)
  }
  return result
}

/// The merge's own last row or column when everything after `last` in it is
/// hidden: the printed edge is then the merge's edge. A merge that goes on
/// visibly (next page, outside the area) is cut at `last`.
function pastHidden(last: number, end: number, sizePt: (index: number) => number): number {
  for (let index = last + 1; index < end; index++) if (sizePt(index) > 0) return last
  return end - 1
}

/// Merge anchors, and the cells each merge covers. Only covered cells inside
/// `area` are recorded: the layout looks cells up within it alone, so a
/// one-cell print inside a 400 x 400 merge stays one entry instead of 159,999
/// (genoffice#2788).
export function mergeMaps(worksheet: PrintWorksheet, area: PrintArea) {
  const anchors = new Map<string, { rows: number; columns: number }>()
  const covered = new Map<string, readonly [number, number]>()
  for (const merge of worksheet.getMergedRanges()) {
    const row = merge.getRow()
    const column = merge.getColumn()
    const lastRow = row + merge.getHeight() - 1
    const lastColumn = column + merge.getWidth() - 1
    if (row > area.endRow || column > area.endColumn) continue
    if (lastRow < area.startRow) continue
    if (lastColumn < area.startColumn) continue
    anchors.set(`${row}:${column}`, { rows: merge.getHeight(), columns: merge.getWidth() })
    const toRow = Math.min(lastRow, area.endRow)
    const toColumn = Math.min(lastColumn, area.endColumn)
    for (let r = Math.max(row, area.startRow); r <= toRow; r += 1) {
      for (let c = Math.max(column, area.startColumn); c <= toColumn; c += 1) {
        if (r !== row || c !== column) covered.set(`${r}:${c}`, [row, column])
      }
    }
  }
  return { anchors, covered }
}

function cellDisplay(worksheet: PrintWorksheet, row: number, column: number): string {
  return worksheet.getRange(row, column, 1, 1).getDisplayValues()[0]?.[0] ?? ''
}

/// Borders paint as inset shadows (no layout share, unlike CSS borders, so
/// the planned row heights hold); `edges` says which of the cell's four
/// edges it owns.
function printAlign(style: PrintCellStyle | null | undefined): number | undefined {
  return isCenterAcross(style) ? 2 : style?.ht
}

function cellCss(
  style: PrintCellStyle | null,
  rawValue: unknown,
  gridlines: boolean,
  edges: { top: boolean; bottom: boolean; left: boolean; right: boolean },
): string {
  const rules = textRules(style)
  if (style?.bg?.rgb) rules.push(`background:${cssColor(style.bg.rgb)}`)
  const ht = printAlign(style)
  const align =
    ht === 1
      ? 'left'
      : ht === 2
        ? 'center'
        : ht === 3
          ? 'right'
          : typeof rawValue === 'number'
            ? 'right'
            : typeof rawValue === 'boolean'
              ? 'center'
              : 'left'
  rules.push(`text-align:${align}`)
  rules.push(
    style?.tb === 3 && !isCenterAcross(style)
      ? 'white-space:pre-wrap;word-break:break-word'
      : 'white-space:pre',
  )
  const shadows: string[] = []
  const edge = (
    key: 't' | 'b' | 'l' | 'r',
    draw: boolean,
    offset: (width: number) => string,
  ): void => {
    const border = borderEdge(style, key)
    if (border && draw) {
      shadows.push(
        `inset ${offset(printBorderWidthPt(border.s))} 0 ${cssColor(border.cl?.rgb ?? '#000000')}`,
      )
    } else if (gridlines && draw) {
      shadows.push(`inset ${offset(GRIDLINE_PT)} 0 #c0c0c0`)
    }
  }
  edge('t', edges.top, (width) => `0 ${width}pt`)
  edge('b', edges.bottom, (width) => `0 -${width}pt`)
  edge('l', edges.left, (width) => `${width}pt 0`)
  edge('r', edges.right, (width) => `-${width}pt 0`)
  if (shadows.length > 0) rules.push(`box-shadow:${shadows.join(',')}`)
  return rules.join(';')
}

// a font name comes straight from styles.xml; anything outside the whitelist could
// close the style attribute and inject markup into the exported page
function fontFamily(style: PrintCellStyle | null): string | undefined {
  return style?.ff?.replace(/[^\p{L}\p{N} \-_.]/gu, '') || undefined
}

// fallbacks mirror the body stack: an uninstalled family (e.g. Aptos)
// must not drop to the browser's serif default in the exported page
function fontStack(family: string | undefined): string {
  return `${family ? `'${family}',` : ''}Calibri,'Helvetica Neue',Arial,${printCjkFonts(getLang())},sans-serif`
}

function textDecorationRules(style: PrintCellStyle | null): string[] {
  const rules: string[] = []
  const decorations = [
    style?.ul?.s === 1 ? 'underline' : '',
    style?.st?.s === 1 ? 'line-through' : '',
  ].filter(Boolean)
  if (decorations.length > 0) rules.push(`text-decoration:${decorations.join(' ')}`)
  // Univer TextDecoration.DOUBLE = 10
  if (style?.ul?.s === 1 && style?.ul?.t === 10) rules.push('text-decoration-style:double')
  return rules
}

/// The font and colour of a cell's text.
function textRules(style: PrintCellStyle | null): string[] {
  const rules: string[] = []
  if (style?.bl === 1) rules.push('font-weight:700')
  if (style?.it === 1) rules.push('font-style:italic')
  rules.push(...textDecorationRules(style))
  if (style?.fs) rules.push(`font-size:${round(style.fs)}pt`)
  const family = fontFamily(style)
  if (family) rules.push(`font-family:${fontStack(family)}`)
  if (style?.cl?.rgb) rules.push(`color:${cssColor(style.cl.rgb)}`)
  return rules
}

/// The cell's font as a CSS font shorthand, as the page sets it.
function printFont(style: PrintCellStyle | null): string {
  return (
    `${style?.it === 1 ? 'italic ' : ''}${style?.bl === 1 ? '700 ' : ''}` +
    `${round(style?.fs ?? 11)}pt ${fontStack(fontFamily(style))}`
  )
}

function cssColor(rgb: string): string {
  return /^(#[0-9a-fA-F]{3,8}|rgba?\([\d ,.%]+\))$/.test(rgb) ? rgb : '#000'
}

function escapeHtml(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

function escapeAttribute(value: string): string {
  return escapeHtml(value).replace(/"/g, '&quot;')
}

function clamp(value: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, value))
}

function round(value: number): number {
  return Math.round(value * 100) / 100
}

function round4(value: number): number {
  return Math.round(value * 10000) / 10000
}
