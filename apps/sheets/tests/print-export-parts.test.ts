/**
 * A PDF export too large for one request goes in parts: runs of whole pages,
 * each under the part cap, that the main process joins in order. A sheet of
 * tens of thousands of cells lays out instead of being refused.
 */
import { describe, expect, it } from 'vitest'

import type { EffectivePageSetup } from '../src/renderer/print-settings'
import {
  layoutSheetPrint,
  printRequest,
  printRequestParts,
  type PrintWorksheet,
} from '../src/renderer/print-html'

function worksheet(rows: number, columns: number): PrintWorksheet {
  const block = (row: number, column: number, numRows = 1, numColumns = 1) =>
    Array.from({ length: numRows }, (_, i) =>
      Array.from({ length: numColumns }, (_, j) => `R${row + i}C${column + j}`),
    )
  return {
    getLastRow: () => rows - 1,
    getLastColumn: () => columns - 1,
    getRowHeight: () => 20,
    getColumnWidth: () => 80,
    getMergedRanges: () => [],
    getRange: ((row: number, column: number, numRows?: number, numColumns?: number) => ({
      getDisplayValues: () => block(row, column, numRows, numColumns),
      getValues: () => block(row, column, numRows, numColumns),
      getCellStyleData: () => null,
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
} as never

const layout = (rows: number, columns: number) =>
  layoutSheetPrint(
    worksheet(rows, columns),
    setup,
    'Book',
    'S1',
    new Map(),
    { visuals: [], css: '' },
    {
      now: new Date(2026, 0, 2),
    },
  )

const pageCount = (html: string) => html.match(/class="page /g)?.length ?? 0

describe('PDF export in parts', () => {
  it('a job under the cap stays one request, the same as before', () => {
    const document = layout(200, 6)
    expect(printRequestParts([document], 'Book.pdf')).toEqual([
      printRequest([document], 'Book.pdf'),
    ])
  })

  it('a job over the cap goes as runs of whole pages under it, in order, numbered over the job', () => {
    const document = layout(2000, 6)
    const total = document.pages.length
    const whole = printRequest([document], 'Book.pdf').html.length
    const cap = Math.ceil(whole / 4)
    const parts = printRequestParts([document], 'Book.pdf', cap)
    expect(parts.length).toBeGreaterThanOrEqual(4)
    expect(parts.reduce((sum, part) => sum + pageCount(part.html), 0)).toBe(total)
    for (const part of parts) expect(part.html.length).toBeLessThan(cap + 50_000)
    // every row prints in exactly one part, and the parts follow the sheet
    const partOf = (row: number) =>
      parts.flatMap((part, index) => (part.html.includes(`>R${row}C1<`) ? [index] : []))
    expect(partOf(0)).toEqual([0])
    expect(partOf(1999)).toEqual([parts.length - 1])
    const sampled = [0, 300, 700, 1100, 1500, 1999].map(partOf)
    for (const found of sampled) expect(found).toHaveLength(1)
    expect(sampled.map((found) => found[0])).toEqual(
      [...sampled.map((found) => found[0])].sort((a, b) => a! - b!),
    )
  })

  it('splits only the pages asked for, as the Print dialog exports a page range', () => {
    const document = layout(2000, 6)
    const total = document.pages.length
    const from = 3
    const to = total - 2
    const cap = Math.ceil(printRequest([document], 'Book.pdf').html.length / 4)
    const parts = printRequestParts(
      [document],
      'Book.pdf',
      cap,
      (page) => page >= from && page <= to,
    )
    expect(parts.length).toBeGreaterThan(1)
    expect(parts.reduce((sum, part) => sum + pageCount(part.html), 0)).toBe(to - from + 1)
    // the first and last rows of the sheet lie on the pages left out
    for (const part of parts) {
      expect(part.html).not.toContain('>R0C0<')
      expect(part.html).not.toContain('>R1999C0<')
    }
  })

  it('counts the header picture every page carries, so no part outgrows the cap', () => {
    const picture = {
      dataUrl: `data:image/png;base64,${'A'.repeat(50_000)}`,
      widthPt: 20,
      heightPt: 20,
    }
    const document = layoutSheetPrint(
      worksheet(600, 6),
      { ...(setup as object), header: { center: '&G' } } as never,
      'Book',
      'S1',
      new Map([['CH', picture]]),
      { visuals: [], css: '' },
      { now: new Date(2026, 0, 2) },
    )
    const cap = 400_000
    const parts = printRequestParts([document], 'Book.pdf', cap)
    expect(parts.length).toBeGreaterThan(1)
    expect(parts.reduce((sum, part) => sum + pageCount(part.html), 0)).toBe(document.pages.length)
    // one page with its picture may run a part over; a part never holds a second one past the cap
    for (const part of parts) expect(part.html.length).toBeLessThan(cap + 80_000)
  })

  it('lays out a 3,651 x 21 sheet (76,671 cells) instead of refusing it', () => {
    expect(layout(3651, 21).pages.length).toBeGreaterThan(100)
  })
})
