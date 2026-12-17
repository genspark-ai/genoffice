import { describe, expect, it } from 'vitest'

import type { EffectivePageSetup } from '../src/renderer/print-settings'
import { layoutSheetPrint, type PrintWorksheet } from '../src/renderer/print-html'

type Cell = string | number | ''
/// the cell style the layout reads, as the worksheet hands it over
type PrintCellStyle = NonNullable<
  ReturnType<ReturnType<PrintWorksheet['getRange']>['getCellStyleData']>
>

/// one row of cells, 64 px (48 pt) columns, with a style per column
function worksheet(
  cells: readonly Cell[],
  styles: readonly (PrintCellStyle | null)[] = [],
  merges: readonly [column: number, width: number][] = [],
): PrintWorksheet {
  const block = (column: number, numColumns = 1) => [cells.slice(column, column + numColumns)]
  return {
    getLastRow: () => 0,
    getLastColumn: () => cells.length - 1,
    getRowHeight: () => 20,
    getColumnWidth: () => 64,
    getMergedRanges: () =>
      merges.map(([column, width]) => ({
        getRow: () => 0,
        getColumn: () => column,
        getHeight: () => 1,
        getWidth: () => width,
      })),
    getRange: ((_row: number, column: number, _numRows?: number, numColumns?: number) => ({
      getDisplayValues: () => block(column, numColumns).map((row) => row.map(String)),
      getValues: () => block(column, numColumns),
      getCellStyleData: () => styles[column] ?? null,
    })) as PrintWorksheet['getRange'],
  }
}

const setup: EffectivePageSetup = {
  orientation: 'portrait',
  paperSize: 9,
  scale: 100,
  fitToWidth: 0,
  fitToHeight: 0,
  fitToPage: false,
  margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
  printGridlines: false,
  printHeadings: false,
  printAreas: [],
  printTitles: null,
  printTitleColumns: null,
  header: null,
  footer: null,
  firstPage: null,
  evenPages: null,
  headerFooterScaleWithDoc: true,
  headerFooterPictures: [],
}

const body = (sheet: PrintWorksheet): string =>
  layoutSheetPrint(
    sheet,
    setup,
    'Book',
    'S1',
    new Map(),
    { visuals: [], css: '' },
    {
      now: new Date(2026, 0, 2),
      selection: null,
    },
  )
    .pages.map((page) => page.body)
    .join('\n')

/// the style of the box that holds a cell's text
const box = (html: string, column: number): string =>
  new RegExp(`data-rc="0:${column}" style="([^"]*)"`).exec(html)?.[1] ?? ''

describe('text running over the empty cells beside it, as Excel prints it', () => {
  it('runs left-aligned text to the right, up to the first cell that holds a value', () => {
    const html = body(worksheet(['A long label', '', '', 'x', '']))
    // its own 48pt and the two empty cells after it, not the one holding x
    expect(box(html, 0)).toContain('width:144pt')
    expect(box(html, 0)).not.toContain('margin-left')
    expect(html).toMatch(/overflow:visible[^>]*><div class="c" data-rc="0:0"/)
  })

  it('runs right-aligned text to the left', () => {
    const html = body(worksheet(['', '', 'Right', 'x'], [null, null, { ht: 3 }]))
    expect(box(html, 2)).toContain('width:144pt')
    expect(box(html, 2)).toContain('margin-left:-96pt')
  })

  it('runs centred text out to both sides by the narrower room', () => {
    // one empty cell to the left before a value, two to the right
    const html = body(worksheet(['k', '', 'Centred', '', '', 'v'], [null, null, { ht: 2 }]))
    expect(box(html, 2)).toContain('width:144pt')
    expect(box(html, 2)).toContain('margin-left:-48pt')
  })

  it('keeps numbers, wrapped text and merged cells to their own box', () => {
    const numbers = body(worksheet([1234567, '', '']))
    expect(box(numbers, 0)).not.toContain('width:')
    // Univer's wrap strategy: 2 clips, 3 wraps; either keeps the text in its box
    const wrapped = body(worksheet(['Wrapped text', '', ''], [{ tb: 3 }]))
    expect(box(wrapped, 0)).not.toContain('width:')
    const merged = body(worksheet(['Merged', '', '', ''], [], [[0, 2]]))
    expect(box(merged, 0)).not.toContain('width:')
  })

  it('does not run over a neighbour that holds a value', () => {
    const html = body(worksheet(['Label', 'next']))
    expect(box(html, 0)).not.toContain('width:')
    expect(html).not.toContain('overflow:visible')
  })
})
