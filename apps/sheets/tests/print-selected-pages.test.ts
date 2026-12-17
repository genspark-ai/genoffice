/**
 * genoffice#2788: printing a selection of pages builds and reads only those
 * pages. Page bodies are built when emitted, and each reads its own cells.
 */
import { describe, expect, it } from 'vitest'

import type { EffectivePageSetup } from '../src/renderer/print-settings'
import {
  assemblePrintHtml,
  layoutSheetPrint,
  type PrintWorksheet,
} from '../src/renderer/print-html'

/// `rows` x `columns` of `R<row>C<column>` (numbers in column 0), counting every cell read
function worksheet(rows: number, columns: number) {
  let cellsRead = 0
  const value = (row: number, column: number): unknown => (column === 0 ? row : `R${row}C${column}`)
  const block = (row: number, column: number, numRows = 1, numColumns = 1, asText = true) => {
    cellsRead += numRows * numColumns
    return Array.from({ length: numRows }, (_, i) =>
      Array.from({ length: numColumns }, (_, j) => {
        const v = value(row + i, column + j)
        return asText ? String(v) : v
      }),
    )
  }
  const sheet: PrintWorksheet = {
    getLastRow: () => rows - 1,
    getLastColumn: () => columns - 1,
    getRowHeight: () => 20,
    getColumnWidth: () => 80,
    getMergedRanges: () => [],
    getRange: ((row: number, column: number, numRows?: number, numColumns?: number) => ({
      getDisplayValues: () => block(row, column, numRows, numColumns) as string[][],
      getValues: () => block(row, column, numRows, numColumns, false),
      getCellStyleData: () => null,
    })) as PrintWorksheet['getRange'],
  }
  return { sheet, cellsRead: () => cellsRead, reset: () => (cellsRead = 0) }
}

function setup(overrides: Partial<EffectivePageSetup> = {}): EffectivePageSetup {
  return {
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
    ...overrides,
  }
}

const layout = (sheet: PrintWorksheet, overrides: Partial<EffectivePageSetup> = {}) =>
  layoutSheetPrint(
    sheet,
    setup(overrides),
    'Book',
    'S1',
    new Map(),
    { visuals: [], css: '' },
    {
      now: new Date(2026, 0, 2),
    },
  )

describe('printing selected pages (genoffice#2788)', () => {
  it('reads only the selected page of a 2,000-row sheet', () => {
    const ws = worksheet(2000, 20)
    const document = layout(ws.sheet)
    expect(document.pages.length).toBeGreaterThan(50)
    // laying the pages out reads no cell values
    expect(ws.cellsRead()).toBe(0)
    const job = assemblePrintHtml([document], (page) => page === 1)
    expect(job.pages).toEqual([{ document: 0, page: 0 }])
    const first = document.pages[0]!.page
    const pageCells = (first.rowEnd - first.rowStart + 1) * (first.colEnd - first.colStart + 1)
    // display and raw of page 1, nothing more
    expect(ws.cellsRead()).toBe(2 * pageCells)
    expect(job.html).toContain('R0C1')
    expect(job.html).not.toContain(`R${first.rowEnd + 1}C1`)
  })

  it('builds the same page as a whole-job print, and each body once', () => {
    const ws = worksheet(300, 12)
    const document = layout(ws.sheet)
    const whole = assemblePrintHtml([layout(worksheet(300, 12).sheet)])
    const pageCount = document.pages.length
    expect(pageCount).toBeGreaterThan(2)
    const last = assemblePrintHtml([document], (page) => page === pageCount)
    // the last page's markup appears verbatim in the whole job
    const body = document.pages[pageCount - 1]!.body
    expect(whole.html).toContain(body)
    expect(last.html).toContain(body)
    ws.reset()
    void document.pages[pageCount - 1]!.body
    expect(ws.cellsRead()).toBe(0)
  })

  it('keeps title rows inside the print area right-aligned as numbers', () => {
    const ws = worksheet(400, 4)
    const document = layout(ws.sheet, { printTitles: '1:2' })
    expect(document.pages.length).toBeGreaterThan(1)
    // page 2 repeats rows 1-2 from the print area; A2 holds the number 1
    const second = document.pages[1]!.body
    const titleCell = /<td[^>]*style="([^"]*)"[^>]*><div class="c" data-rc="1:0"/.exec(second)
    const bodyNumber = new RegExp(
      `<td[^>]*style="([^"]*)"[^>]*><div class="c" data-rc="${document.pages[1]!.page.rowStart}:0"`,
    ).exec(second)
    expect(titleCell?.[1]).toBeDefined()
    expect(titleCell?.[1]).toBe(bodyNumber?.[1])
  })
})
