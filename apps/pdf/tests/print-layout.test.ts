import { describe, expect, it } from 'vitest'

import {
  DEFAULT_PRINT_LAYOUT,
  bookletSheetCount,
  bookletSides,
  isPlainLayout,
  multipleCell,
  multipleGrid,
  planPrintSheets,
  sanitizePrintLayout,
  type PrintLayout,
} from '../src/shared/print-layout'

const A4 = { width: 595.28, height: 841.89 }
const A4L = { width: 841.89, height: 595.28 }
const layout = (over: Partial<PrintLayout>): PrintLayout => ({ ...DEFAULT_PRINT_LAYOUT, ...over })
const pages = (n: number, box = A4) => Array.from({ length: n }, () => box)

describe('bookletSides', () => {
  it('puts eight pages in saddle-stitch order: 8|1 2|7 on the first sheet, 6|3 4|5 on the second', () => {
    expect(bookletSides(8)).toEqual([
      { front: [7, 0], back: [1, 6] },
      { front: [5, 2], back: [3, 4] },
    ])
  })

  it('pads to a multiple of four with blanks (indexes past the last page)', () => {
    const sides = bookletSides(5)
    expect(sides).toHaveLength(2)
    expect(sides[0]).toEqual({ front: [7, 0], back: [1, 6] })
    expect(bookletSheetCount(5)).toBe(2)
    expect(bookletSheetCount(1)).toBe(1)
  })

  it('mirrors every side for right binding', () => {
    expect(bookletSides(4, 'right')).toEqual([{ front: [0, 3], back: [2, 1] }])
  })
})

describe('planPrintSheets: booklet', () => {
  it('prints both sides of each sheet, two pages side by side on landscape paper', () => {
    const sheets = planPrintSheets(pages(8), layout({ mode: 'booklet' }))
    expect(sheets).toHaveLength(4)
    expect(sheets[0]!.width).toBeCloseTo(A4L.width)
    expect(sheets[0]!.height).toBeCloseTo(A4L.height)
    expect(sheets[0]!.items.map((i) => i.page)).toEqual([7, 0])
    expect(sheets[1]!.items.map((i) => i.page)).toEqual([1, 6])
    // an A4 page in half an A4 landscape sheet: scaled to A5
    expect(sheets[0]!.items[0]!.scale).toBeCloseTo(Math.SQRT1_2, 3)
    expect(sheets[0]!.items[1]!.x).toBeGreaterThanOrEqual(A4L.width / 2 - 0.01)
  })

  it('leaves blank halves empty', () => {
    const sheets = planPrintSheets(pages(5), layout({ mode: 'booklet' }))
    expect(sheets[0]!.items.map((i) => i.page)).toEqual([0])
    expect(sheets[1]!.items.map((i) => i.page)).toEqual([1])
  })

  it('prints only the fronts or the backs, and a range of sheets', () => {
    const fronts = planPrintSheets(pages(8), layout({ mode: 'booklet', bookletSubset: 'front' }))
    expect(fronts.map((s) => s.items.map((i) => i.page))).toEqual([
      [7, 0],
      [5, 2],
    ])
    const backs = planPrintSheets(pages(8), layout({ mode: 'booklet', bookletSubset: 'back' }))
    expect(backs.map((s) => s.items.map((i) => i.page))).toEqual([
      [1, 6],
      [3, 4],
    ])
    const second = planPrintSheets(pages(8), layout({ mode: 'booklet', sheetFrom: 2, sheetTo: 2 }))
    expect(second.map((s) => s.items.map((i) => i.page))).toEqual([
      [5, 2],
      [3, 4],
    ])
  })
})

describe('planPrintSheets: multiple', () => {
  it('lays two portrait pages side by side on a landscape sheet', () => {
    const sheets = planPrintSheets(pages(3), layout({ mode: 'multiple', perSheet: 2 }))
    expect(sheets).toHaveLength(2)
    expect(sheets[0]!.width).toBeCloseTo(A4L.width)
    expect(sheets[0]!.items[0]!.x).toBeLessThan(sheets[0]!.items[1]!.x)
    expect(sheets[1]!.items).toHaveLength(1)
  })

  it('takes the grid for the sheet orientation, and the order Acrobat offers', () => {
    expect(multipleGrid(2, true)).toEqual({ cols: 2, rows: 1 })
    expect(multipleGrid(6, false)).toEqual({ cols: 2, rows: 3 })
    expect(multipleGrid(6, true)).toEqual({ cols: 3, rows: 2 })
    expect(multipleGrid(9, false)).toEqual({ cols: 3, rows: 3 })
    expect([0, 1, 2, 3].map((i) => multipleCell(i, 2, 2, 'horizontal'))).toEqual([
      { col: 0, row: 0 },
      { col: 1, row: 0 },
      { col: 0, row: 1 },
      { col: 1, row: 1 },
    ])
    expect(multipleCell(1, 2, 2, 'vertical')).toEqual({ col: 0, row: 1 })
    expect(multipleCell(0, 2, 2, 'horizontalReversed')).toEqual({ col: 1, row: 0 })
    expect(multipleCell(1, 2, 2, 'verticalReversed')).toEqual({ col: 1, row: 1 })
  })

  it('draws a border round each placed page when asked', () => {
    const [sheet] = planPrintSheets(
      pages(4),
      layout({ mode: 'multiple', perSheet: 4, pageBorder: true }),
    )
    expect(sheet!.borders).toHaveLength(4)
  })
})

describe('planPrintSheets: size', () => {
  it('keeps each page on its own paper by default', () => {
    const sheets = planPrintSheets([A4, A4L], DEFAULT_PRINT_LAYOUT)
    expect(sheets.map((s) => [s.width, s.height])).toEqual([
      [A4.width, A4.height],
      [A4L.width, A4L.height],
    ])
    expect(sheets.every((s) => s.items[0]!.scale === 1)).toBe(true)
  })

  it('fits, shrinks or keeps the actual size on a chosen paper, turned to the page', () => {
    const letterOnA5 = { width: 612, height: 792 }
    const fit = planPrintSheets([letterOnA5], layout({ paper: 'A5' }))[0]!
    expect(fit.items[0]!.scale).toBeCloseTo(419.53 / 612, 3)
    const actual = planPrintSheets([letterOnA5], layout({ paper: 'A5', sizing: 'actual' }))[0]!
    expect(actual.items[0]!.scale).toBe(1)
    const shrinkSmall = planPrintSheets(
      [{ width: 300, height: 400 }],
      layout({ paper: 'A4', sizing: 'shrink' }),
    )[0]!
    expect(shrinkSmall.items[0]!.scale).toBe(1)
    const custom = planPrintSheets([A4], layout({ sizing: 'custom', customScale: 50 }))[0]!
    expect(custom.items[0]!.scale).toBe(0.5)
    const turned = planPrintSheets([A4L], layout({ paper: 'A4' }))[0]!
    expect(turned.width).toBeCloseTo(A4L.width)
  })

  it('prints the last sheet first when reversed', () => {
    const sheets = planPrintSheets(pages(3), layout({ reverse: true }))
    expect(sheets.map((s) => s.items[0]!.page)).toEqual([2, 1, 0])
  })
})

describe('isPlainLayout and sanitizePrintLayout', () => {
  it('knows the default prints the file as it is', () => {
    expect(isPlainLayout(DEFAULT_PRINT_LAYOUT)).toBe(true)
    expect(isPlainLayout(layout({ mode: 'booklet' }))).toBe(false)
    expect(isPlainLayout(layout({ markups: false }))).toBe(false)
    expect(isPlainLayout(layout({ sizing: 'custom', customScale: 100 }))).toBe(true)
  })

  it('falls back to the default for anything malformed', () => {
    expect(sanitizePrintLayout(null)).toEqual(DEFAULT_PRINT_LAYOUT)
    const s = sanitizePrintLayout({
      mode: 'poster',
      perSheet: 99,
      paper: 'A4',
      binding: 'right',
      sheetFrom: 2,
    })
    expect(s.mode).toBe('size')
    expect(s.perSheet).toBe(DEFAULT_PRINT_LAYOUT.perSheet)
    expect(s.paper).toBe('A4')
    expect(s.binding).toBe('right')
    expect(s.sheetFrom).toBe(2)
  })
})
