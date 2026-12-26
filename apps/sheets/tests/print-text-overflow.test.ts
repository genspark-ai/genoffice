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

  it('keeps the end of right-aligned text that is too long for its room', () => {
    const html = body(worksheet(['', 'Right', 'x'], [null, { ht: 3 }]))
    expect(box(html, 1)).toContain('justify-content:flex-end')
    expect(html).toContain('<span style="flex:none;width:auto">Right</span>')
    // wrapped text breaks into lines instead
    const wrapped = body(worksheet(['', 'Right', 'x'], [null, { ht: 3, tb: 3 }]))
    expect(box(wrapped, 1)).not.toContain('justify-content')
  })

  it('runs centred text out to both sides by the narrower room', () => {
    // one empty cell to the left before a value, two to the right
    const html = body(worksheet(['k', '', 'Centred', '', '', 'v'], [null, null, { ht: 2 }]))
    expect(box(html, 2)).toContain('width:144pt')
    expect(box(html, 2)).toContain('margin-left:-48pt')
  })

  it('centres a center-across cell over the blank cells that carry the alignment too', () => {
    const across = { ht: 7 }
    const html = body(worksheet(['Title', '', '', '', 'x'], [across, across, across, null]))
    // its own 48pt and the two blank center-across cells, not the plain blank one
    expect(box(html, 0)).toContain('width:144pt')
    expect(box(html, 0)).not.toContain('margin-left')
    expect(html).toMatch(/<td style="[^"]*text-align:center[^"]*"><div class="c" data-rc="0:0"/)
  })

  it('ends a center-across run at a value, and gives a number or wrapped text the run too', () => {
    const across = { ht: 7 }
    const split = body(worksheet(['One', '', 'Two', '', ''], Array(5).fill(across)))
    expect(box(split, 0)).toContain('width:96pt')
    expect(box(split, 2)).toContain('width:144pt')
    const number = body(worksheet([1234, '', ''], Array(3).fill(across)))
    expect(box(number, 0)).toContain('width:144pt')
    const wrapped = body(worksheet(['Wrapped', '', ''], Array(3).fill({ ht: 7, tb: 3 })))
    expect(box(wrapped, 0)).toContain('width:144pt')
    expect(wrapped).not.toContain('pre-wrap')
  })

  it('centres a center-across cell with no run in its own box like centred text', () => {
    const html = body(worksheet(['k', 'Alone', 'v'], [null, { ht: 7 }]))
    expect(box(html, 1)).not.toContain('width:')
    expect(html).toMatch(/text-align:center[^>]*><div class="c" data-rc="0:1"/)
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

/// the same sheet with the stored cells and the grid's column count exposed
function gridSheet(
  cells: readonly Cell[],
  styles: readonly (PrintCellStyle | null)[] = [],
  maxColumns = 40,
): PrintWorksheet {
  return {
    ...worksheet(cells, styles),
    getSheet: () => ({
      getRowVisible: () => true,
      getColVisible: () => true,
      getMaxColumns: () => maxColumns,
      getCellMatrix: () => ({
        getRow: () => Object.fromEntries(cells.map((v, column) => [column, { v }])),
      }),
    }),
  }
}

const pages = (sheet: PrintWorksheet, measureTextPt?: (text: string, font: string) => number) =>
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
      ...(measureTextPt ? { measureTextPt } : {}),
    },
  ).pages

/// 6pt a character
const measure = (text: string): number => text.length * 6

describe('the print range takes in the columns a text runs into, as Excel prints it', () => {
  it('grows past the last used column to hold the text of a row\u2019s last cell', () => {
    // 40 characters = 240pt + 4pt padding: its own 48pt and five more columns
    const [page] = pages(gridSheet(['x', 'A'.repeat(40)]), measure)
    expect(page?.page.colEnd).toBe(6)
    expect(box(page?.body ?? '', 1)).toContain('width:288pt')
  })

  it('leaves the range alone for text that fits, numbers, wrapped and right-aligned text', () => {
    expect(pages(gridSheet(['x', 'short']), measure)[0]?.page.colEnd).toBe(1)
    expect(pages(gridSheet(['x', 12345678901234]), measure)[0]?.page.colEnd).toBe(1)
    const long = 'A'.repeat(40)
    expect(pages(gridSheet(['x', long], [null, { tb: 3 }]), measure)[0]?.page.colEnd).toBe(1)
    expect(pages(gridSheet(['x', long], [null, { ht: 3 }]), measure)[0]?.page.colEnd).toBe(1)
  })

  it('grows by half the excess for centred text', () => {
    // (244 - 48) / 2 = 98pt past the cell: three columns
    const [page] = pages(gridSheet(['x', 'A'.repeat(40)], [null, { ht: 2 }]), measure)
    expect(page?.page.colEnd).toBe(4)
  })

  it('stops at the grid\u2019s last column', () => {
    const [page] = pages(gridSheet(['x', 'A'.repeat(40)], [], 4), measure)
    expect(page?.page.colEnd).toBe(3)
  })

  it('does not grow over hidden columns after the text', () => {
    const sheet = gridSheet(['x', 'A'.repeat(40)])
    const hidden: PrintWorksheet = {
      ...sheet,
      getSheet: () => ({ ...sheet.getSheet!(), getColVisible: (column) => column < 3 }),
    }
    expect(pages(hidden, measure)[0]?.page.colEnd).toBe(2)
  })

  it('keeps the used range without a way to measure text', () => {
    expect(pages(gridSheet(['x', 'A'.repeat(40)]))[0]?.page.colEnd).toBe(1)
  })
})

describe('text that runs past the page\u2019s last column goes on on the next page', () => {
  /// the box of the text carried into the page, and the cell that holds it
  const carriedBox = (html: string): { style: string; span: string; cell: number } | null => {
    const match =
      /<div class="c" style="(position:absolute[^"]*)"><span style="([^"]*)">[^<]*<\/span><\/div><div class="c" data-rc="0:(\d+)"/.exec(
        html,
      )
    return match ? { style: match[1] ?? '', span: match[2] ?? '', cell: Number(match[3]) } : null
  }
  // A4 portrait holds ten 48pt columns
  const split = (cells: readonly Cell[], styles: readonly (PrintCellStyle | null)[] = []) =>
    pages(gridSheet(cells, styles))

  it('carries left-aligned text into the empty cells at the start of the next page', () => {
    const cells: Cell[] = ['A long label', ...Array<Cell>(11).fill(''), 'x']
    const [first, second] = split(cells)
    expect(first?.page.colEnd).toBe(9)
    expect(box(first?.body ?? '', 0)).toContain('width:480pt')
    const carried = carriedBox(second?.body ?? '')
    // the two empty cells before x; the text starts 480pt - 2pt padding to the left
    expect(carried?.cell).toBe(10)
    expect(carried?.style).toContain('width:96pt')
    expect(carried?.span).toContain('margin-left:-478pt')
    expect(second?.body).toContain('A long label')
  })

  it('carries right-aligned text into the empty cells at the end of the page before', () => {
    const cells: Cell[] = ['x', ...Array<Cell>(10).fill(''), 'Right']
    const [first, second] = split(cells, [...Array<null>(11).fill(null), { ht: 3 }])
    expect(second?.page.colStart).toBe(10)
    const carried = carriedBox(first?.body ?? '')
    // columns 1 to 9 are empty; the text ends 96pt - 2pt padding past the page
    expect(carried?.cell).toBe(1)
    expect(carried?.style).toContain('width:432pt')
    expect(carried?.style).toContain('justify-content:flex-end')
    expect(carried?.span).toContain('margin-right:-94pt')
  })

  it('carries the font of the text, not of the cell it lands in', () => {
    const blanks = Array<Cell>(10).fill('')
    const landing = [...Array<null>(10).fill(null), { bl: 1, fs: 20, cl: { rgb: '#ff0000' } }]
    const [, plain] = split(['Plain label', ...blanks, 'x'], [null, ...landing.slice(1)])
    expect(carriedBox(plain?.body ?? '')?.style).toMatch(
      /;font:11pt [^;]*;line-height:1.2;color:#000$/,
    )
    const [, bold] = split(['Bold label', ...blanks, 'x'], [{ bl: 1, fs: 14, cl: { rgb: '#00f' } }])
    expect(carriedBox(bold?.body ?? '')?.style).toMatch(
      /;font:700 14pt [^;]*;line-height:1.2;color:#00f$/,
    )
  })

  it('carries nothing over a value, from a number, or from wrapped or centred text', () => {
    const blanks = Array<Cell>(9).fill('')
    expect(carriedBox(split(['Label', ...blanks, 'next', 'x'])[1]?.body ?? '')).toBeNull()
    // the nearest cell is the one whose text runs on
    const nearest = split(['Label', 'stop', ...blanks, 'x'])[1]?.body ?? ''
    expect(nearest).toContain('>stop</span></div><div class="c" data-rc="0:10"')
    expect(nearest).not.toContain('Label')
    expect(carriedBox(split([123456, ...blanks, '', 'x'])[1]?.body ?? '')).toBeNull()
    expect(carriedBox(split(['Label', ...blanks, '', 'x'], [{ tb: 3 }])[1]?.body ?? '')).toBeNull()
    expect(carriedBox(split(['Label', ...blanks, '', 'x'], [{ ht: 2 }])[1]?.body ?? '')).toBeNull()
  })

  it('carries nothing when the text is measured to end before the page', () => {
    const cells: Cell[] = ['Short', ...Array<Cell>(10).fill(''), 'x']
    const [, second] = pages(gridSheet(cells), measure)
    expect(carriedBox(second?.body ?? '')).toBeNull()
    const long: Cell[] = ['A'.repeat(90), ...Array<Cell>(10).fill(''), 'x']
    expect(carriedBox(pages(gridSheet(long), measure)[1]?.body ?? '')).not.toBeNull()
  })
})

describe('wrapped text taller than its row', () => {
  it('keeps its first lines when bottom-aligned, as Excel prints it', () => {
    expect(box(body(worksheet(['Wrapped text'], [{ tb: 3 }])), 0)).toContain(
      'align-items:safe flex-end',
    )
    expect(box(body(worksheet(['Wrapped text'], [{ tb: 3, vt: 2 }])), 0)).toContain(
      'align-items:center',
    )
    expect(box(body(worksheet(['One line'])), 0)).toContain('align-items:flex-end')
  })
})
