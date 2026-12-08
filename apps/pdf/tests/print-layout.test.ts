import { describe, expect, it } from 'vitest'

import {
  DEFAULT_PRINT_LAYOUT,
  MAX_POSTER_SHEETS,
  backPassPrints,
  bookletSheetCount,
  bookletSheetRange,
  bookletSides,
  isPlainLayout,
  multipleCell,
  multipleGrid,
  planPrintSheets,
  posterTiles,
  sanitizePrintLayout,
  withChosenPaper,
  withPrinterPapers,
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

  it('holds a sheet range kept from a longer selection to the sheets there are', () => {
    // sheets 3-3 of twelve pages, then the selection shrinks to four pages: one sheet
    const kept = layout({ mode: 'booklet', sheetFrom: 3, sheetTo: 3 })
    expect(bookletSheetRange(kept, bookletSheetCount(4))).toEqual({ from: 1, to: 1 })
    expect(planPrintSheets(pages(4), kept).map((s) => s.items.map((i) => i.page))).toEqual([
      [3, 0],
      [1, 2],
    ])
  })

  it('prints the sheets between From and To whichever is larger', () => {
    const swapped = layout({ mode: 'booklet', bookletSubset: 'front', sheetFrom: 3, sheetTo: 2 })
    expect(planPrintSheets(pages(12), swapped).map((s) => s.items.map((i) => i.page))).toEqual([
      [9, 2],
      [7, 4],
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

  it('takes the grid for the sheet orientation, and the four page orders', () => {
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
      mode: 'tile',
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

describe('planPrintSheets: poster', () => {
  it('spreads a page at 200% over 2 by 2 sheets of its paper, top-left tile first', () => {
    const sheets = planPrintSheets([A4], layout({ mode: 'poster', posterScale: 200 }))
    expect(sheets).toHaveLength(4)
    const [first, second, third] = sheets
    // the top-left tile shows the page's top-left corner: the page's top edge at the sheet's top
    expect(first!.items[0]!.x).toBeCloseTo(0)
    expect(first!.items[0]!.y + A4.height * 2).toBeCloseTo(A4.height)
    expect(second!.items[0]!.x).toBeCloseTo(-A4.width)
    expect(third!.items[0]!.y).toBeCloseTo(first!.items[0]!.y + A4.height)
  })

  it('adds tiles for the overlap, and the cut marks and labels asked for', () => {
    expect(posterTiles(A4.width * 2, A4.height * 2, A4, 36)).toMatchObject({ cols: 3, rows: 3 })
    const sheets = planPrintSheets(
      [A4],
      layout({
        mode: 'poster',
        posterScale: 200,
        posterOverlap: 36,
        posterCutMarks: true,
        posterLabels: true,
      }),
    )
    expect(sheets).toHaveLength(9)
    expect(sheets[0]!.lines).toHaveLength(2)
    expect(sheets[8]!.lines).toHaveLength(0)
    expect(sheets[1]!.label?.text).toBe('1 (1,2)')
  })

  it('prints a page that fits on one sheet as one tile', () => {
    expect(planPrintSheets([A4], layout({ mode: 'poster', posterScale: 100 }))).toHaveLength(1)
  })

  it('refuses a poster of more sheets than one print holds', () => {
    // the smallest paper under the widest overlap: a step of one point
    const tiny = sanitizePrintLayout({
      mode: 'poster',
      posterScale: 1000,
      posterOverlap: 144,
      paper: 'Custom',
      paperSize: { width: 36, height: 36 },
    })
    expect(() => planPrintSheets([A4], tiny)).toThrow(/at most/)
    const most = layout({ mode: 'poster', posterScale: 1000 })
    expect(planPrintSheets(pages(MAX_POSTER_SHEETS / 100), most)).toHaveLength(MAX_POSTER_SHEETS)
    expect(() => planPrintSheets(pages(MAX_POSTER_SHEETS / 100 + 1), most)).toThrow(/at most/)
  })
})

describe('Page Setup paper', () => {
  it("takes the printer's paper size over the keyword table", () => {
    const f4 = { width: 609.45, height: 935.43 }
    const [sheet] = planPrintSheets([A4], layout({ paper: 'FanFoldGermanLegal', paperSize: f4 }))
    expect(sheet!.width).toBeCloseTo(f4.width)
    expect(sheet!.height).toBeCloseTo(f4.height)
  })

  it('keeps a valid keyword and size from IPC, and drops a malformed one', () => {
    const s = sanitizePrintLayout({ paper: 'A4.Fullbleed', paperSize: { width: 595, height: 842 } })
    expect(s.paper).toBe('A4.Fullbleed')
    expect(s.paperSize).toEqual({ width: 595, height: 842 })
    const bad = sanitizePrintLayout({ paper: 'A4; rm -rf', paperSize: { width: 1, height: 2 } })
    expect(bad.paper).toBe('document')
    expect(bad.paperSize).toBeUndefined()
  })
})

describe("the printer's default paper", () => {
  const papers = [
    { name: 'Letter', width: 612, height: 792 },
    { name: 'A4', width: 595.28, height: 841.89 },
  ]

  it('is shown once the papers load, and an untouched print stays plain', () => {
    const loaded = withPrinterPapers(DEFAULT_PRINT_LAYOUT, papers, 'A4')
    expect(loaded.paper).toBe('A4')
    expect(loaded.paperSize).toEqual({ width: 595.28, height: 841.89 })
    expect(isPlainLayout(loaded)).toBe(true)
    // another printer's papers: still the default, still plain
    const other = withPrinterPapers(loaded, papers, 'Letter')
    expect(other.paper).toBe('Letter')
    expect(isPlainLayout(other)).toBe(true)
  })

  it('lays the pages out again once the user picks a paper, and keeps the pick', () => {
    const loaded = withPrinterPapers(DEFAULT_PRINT_LAYOUT, papers, 'A4')
    const picked = withChosenPaper(loaded, papers[0]!)
    expect(picked.paper).toBe('Letter')
    expect(isPlainLayout(picked)).toBe(false)
    expect(withPrinterPapers(picked, papers, 'A4').paper).toBe('Letter')
    // a printer without the picked paper falls back to its own default
    const fallback = withPrinterPapers(picked, [papers[1]!], 'A4')
    expect(fallback.paper).toBe('A4')
    expect(isPlainLayout(fallback)).toBe(true)
  })

  it("keeps each page's own size when the user picks it", () => {
    const own = withChosenPaper(withPrinterPapers(DEFAULT_PRINT_LAYOUT, papers, 'A4'), 'document')
    expect(own.paper).toBe('document')
    expect(own.paperSize).toBeUndefined()
    expect(isPlainLayout(own)).toBe(true)
    expect(withPrinterPapers(own, papers, 'A4').paper).toBe('document')
  })

  it('is the sheet once a layout asks for one', () => {
    const booklet = {
      ...withPrinterPapers(DEFAULT_PRINT_LAYOUT, papers, 'Letter'),
      mode: 'booklet' as const,
    }
    expect(isPlainLayout(booklet)).toBe(false)
    const [sheet] = planPrintSheets(pages(4), booklet)
    expect(sheet!.width).toBeCloseTo(792)
    expect(sheet!.height).toBeCloseTo(612)
  })
})

describe('reverse order on two sides', () => {
  const pagesOf = (sheets: ReturnType<typeof planPrintSheets>) =>
    sheets.map((s) => s.items.map((i) => i.page))

  it('turns over the pieces of paper by hand, each front with its own back', () => {
    // three pages: paper 1 holds pages 1 / 2, paper 2 holds page 3 / blank
    expect(
      pagesOf(planPrintSheets(pages(3), layout({ reverse: true, sidePass: 'front' }))),
    ).toEqual([[2], [0]])
    expect(pagesOf(planPrintSheets(pages(3), layout({ reverse: true, sidePass: 'back' })))).toEqual(
      [[], [1]],
    )
    expect(
      pagesOf(planPrintSheets(pages(4), layout({ reverse: true, sidePass: 'front' }))),
    ).toEqual([[2], [0]])
    expect(pagesOf(planPrintSheets(pages(4), layout({ reverse: true, sidePass: 'back' })))).toEqual(
      [[3], [1]],
    )
    expect(
      pagesOf(
        planPrintSheets(pages(3), layout({ reverse: true, sidePass: 'back', backReverse: true })),
      ),
    ).toEqual([[1], []])
  })

  it('pairs the sides for a printer that turns the paper itself', () => {
    expect(pagesOf(planPrintSheets(pages(3), layout({ reverse: true, twoSided: true })))).toEqual([
      [2],
      [],
      [0],
      [1],
    ])
    expect(pagesOf(planPrintSheets(pages(4), layout({ reverse: true, twoSided: true })))).toEqual([
      [2],
      [3],
      [0],
      [1],
    ])
    // one side only: nothing to pair, no blank
    expect(pagesOf(planPrintSheets(pages(1), layout({ reverse: true, twoSided: true })))).toEqual([
      [0],
    ])
    // in order, two-sided needs no change
    expect(pagesOf(planPrintSheets(pages(3), layout({ twoSided: true })))).toEqual([[0], [1], [2]])
    expect(sanitizePrintLayout({ twoSided: true }).twoSided).toBe(true)
  })

  it('reverses a two-sided booklet by its sheets, each front before its back', () => {
    expect(pagesOf(planPrintSheets(pages(8), layout({ mode: 'booklet', reverse: true })))).toEqual([
      [5, 2],
      [3, 4],
      [7, 0],
      [1, 6],
    ])
    expect(
      pagesOf(
        planPrintSheets(pages(8), layout({ mode: 'booklet', reverse: true, sidePass: 'front' })),
      ),
    ).toEqual([
      [5, 2],
      [7, 0],
    ])
    expect(
      pagesOf(
        planPrintSheets(pages(8), layout({ mode: 'booklet', reverse: true, sidePass: 'back' })),
      ),
    ).toEqual([
      [3, 4],
      [1, 6],
    ])
  })
})

describe('manual two-sided passes', () => {
  const pagesOf = (sheets: ReturnType<typeof planPrintSheets>) =>
    sheets.map((s) => s.items.map((i) => i.page))

  it('prints the booklet fronts, then the backs, in reverse when asked', () => {
    expect(
      pagesOf(planPrintSheets(pages(8), layout({ mode: 'booklet', sidePass: 'front' }))),
    ).toEqual([
      [7, 0],
      [5, 2],
    ])
    expect(
      pagesOf(planPrintSheets(pages(8), layout({ mode: 'booklet', sidePass: 'back' }))),
    ).toEqual([
      [1, 6],
      [3, 4],
    ])
    expect(
      pagesOf(
        planPrintSheets(pages(8), layout({ mode: 'booklet', sidePass: 'back', backReverse: true })),
      ),
    ).toEqual([
      [3, 4],
      [1, 6],
    ])
  })

  it('splits ordinary sheets into odd fronts and even backs, a blank behind a last odd front', () => {
    expect(pagesOf(planPrintSheets(pages(5), layout({ sidePass: 'front' })))).toEqual([
      [0],
      [2],
      [4],
    ])
    expect(pagesOf(planPrintSheets(pages(5), layout({ sidePass: 'back' })))).toEqual([[1], [3], []])
    expect(
      pagesOf(planPrintSheets(pages(5), layout({ sidePass: 'back', backReverse: true }))),
    ).toEqual([[], [3], [1]])
  })

  it('has no back pass for a job that fits on the fronts', () => {
    expect(backPassPrints(1, layout({}))).toBe(false)
    expect(backPassPrints(2, layout({}))).toBe(true)
    expect(backPassPrints(4, layout({ mode: 'multiple', perSheet: 4 }))).toBe(false)
    expect(backPassPrints(5, layout({ mode: 'multiple', perSheet: 4 }))).toBe(true)
    expect(backPassPrints(1, layout({ mode: 'booklet' }))).toBe(false)
    expect(backPassPrints(2, layout({ mode: 'booklet' }))).toBe(true)
    expect(backPassPrints(1, layout({ mode: 'poster' }))).toBe(true)
  })

  it('never prints a pass as the plain file', () => {
    expect(isPlainLayout(layout({ sidePass: 'front' }))).toBe(false)
    expect(sanitizePrintLayout({ sidePass: 'back', backReverse: true })).toMatchObject({
      sidePass: 'back',
      backReverse: true,
    })
  })
})
