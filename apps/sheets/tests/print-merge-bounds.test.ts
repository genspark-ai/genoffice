import { describe, expect, it } from 'vitest'

import {
  createEditJournal,
  recordPageSetup,
  recordStructuralOp,
} from '../src/renderer/edit-journal'
import { resolveEffectivePageSetup, type EffectivePageSetup } from '../src/renderer/print-settings'
import { layoutSheetPrint, mergeMaps, type PrintWorksheet } from '../src/renderer/print-html'

type Merge = readonly [row: number, column: number, height: number, width: number]

/// `rows` x `columns` grid whose cells read `R<row>C<column>`.
type Borders = Partial<Record<'t' | 'b' | 'l' | 'r', { s: number }>>

function worksheet(
  rows: number,
  columns: number,
  merges: readonly Merge[],
  borders: Readonly<Record<string, Borders>> = {},
  hidden: { rows?: readonly number[]; columns?: readonly number[] } = {},
): PrintWorksheet {
  const block = (row: number, column: number, numRows = 1, numColumns = 1) =>
    Array.from({ length: numRows }, (_, i) =>
      Array.from({ length: numColumns }, (_, j) => `R${row + i}C${column + j}`),
    )
  return {
    getSheet: () => ({
      getRowVisible: (row: number) => !hidden.rows?.includes(row),
      getColVisible: (column: number) => !hidden.columns?.includes(column),
    }),
    getLastRow: () => rows - 1,
    getLastColumn: () => columns - 1,
    getRowHeight: () => 20,
    getColumnWidth: () => 64,
    getMergedRanges: () =>
      merges.map(([row, column, height, width]) => ({
        getRow: () => row,
        getColumn: () => column,
        getHeight: () => height,
        getWidth: () => width,
      })),
    getRange: ((row: number, column: number, numRows?: number, numColumns?: number) => ({
      getDisplayValues: () => block(row, column, numRows, numColumns),
      getValues: () => block(row, column, numRows, numColumns),
      getCellStyleData: () =>
        borders[`${row}:${column}`] ? { bd: borders[`${row}:${column}`] } : null,
    })) as PrintWorksheet['getRange'],
  }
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

const print = (sheet: PrintWorksheet, overrides: Partial<EffectivePageSetup>, selection?: string) =>
  layoutSheetPrint(
    sheet,
    setup(overrides),
    'Book',
    'S1',
    new Map(),
    { visuals: [], css: '' },
    {
      now: new Date(2026, 0, 2),
      selection: selection ?? null,
    },
  )
    .pages.map((page) => page.body)
    .join('\n')

describe('mergeMaps (genoffice#2788)', () => {
  it('records only the covered cells inside the area', () => {
    const sheet = worksheet(400, 400, [[0, 0, 400, 400]])
    const one = mergeMaps(sheet, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })
    expect(one.covered.size).toBe(0)
    expect(one.anchors.get('0:0')).toEqual({ rows: 400, columns: 400 })

    const block = mergeMaps(sheet, { startRow: 4, endRow: 8, startColumn: 2, endColumn: 5 })
    expect(block.covered.size).toBe(5 * 4)
    expect(block.covered.get('4:2')).toEqual([0, 0])
    expect(block.covered.has('9:2')).toBe(false)
  })

  it('still skips merges that miss the area', () => {
    const sheet = worksheet(20, 20, [
      [0, 0, 2, 2],
      [10, 10, 3, 3],
    ])
    const maps = mergeMaps(sheet, { startRow: 4, endRow: 8, startColumn: 4, endColumn: 8 })
    expect(maps.anchors.size).toBe(0)
    expect(maps.covered.size).toBe(0)
  })
})

describe('printing inside a merge (genoffice#2788)', () => {
  it('prints one cell of a 400 x 400 merge as that cell', () => {
    const body = print(worksheet(400, 400, [[0, 0, 400, 400]]), {}, 'A1:A1')
    expect(body).toContain('rowspan="1" colspan="1"')
    expect(body).toContain('R0C0')
  })

  it('prints the covered cells of a merge whose anchor is outside the area as plain cells', () => {
    // C3:E6 merged, D4:F8 printed: the anchor C3 is not printed, so nothing spans
    const body = print(worksheet(10, 10, [[2, 2, 4, 3]]), {}, 'D4:F8')
    expect(body).not.toContain('rowspan')
    expect(body.match(/<td/g)).toHaveLength(5 * 3)
  })

  it('keeps a repeated title row’s merge spanning the printed columns', () => {
    const body = print(worksheet(12, 4, [[0, 0, 1, 3]]), {
      printAreas: ['A5:C8'],
      printTitles: '1:1',
    })
    expect(body).toContain('colspan="3"')
    expect(body).toContain('R0C0')
    expect(body).not.toContain('R0C1')
  })
})

describe('a merge\u2019s far borders (genoffice#3293)', () => {
  const shadowOf = (body: string, text: string): string =>
    new RegExp(`<td[^>]*style="([^"]*)"[^>]*>(?:(?!</td>).)*${text}`).exec(body)?.[1] ?? ''

  it('prints the far border after inserting a column left of a newly set print area', () => {
    const journal = createEditJournal()
    recordPageSetup(journal, 's', { printArea: 'A1:F2' })
    recordStructuralOp(journal, 's', { kind: 'insert-cols', index: 0, count: 1 })
    const page = resolveEffectivePageSetup(
      journal.pageSetup.get('s')!,
      null,
      null,
      journal.structuralOps.get('s'),
    )
    const body = print(worksheet(2, 8, [[0, 1, 1, 6]], { '0:6': { r: { s: 1 } } }), page)
    expect(shadowOf(body, 'R0C1')).toContain('inset -0.75pt 0 0 #000000')
    expect(body).toContain('R1C6')
    expect(body).not.toContain('R1C7')
  })

  it('draws the right border stored on the last column of a one-row merge', () => {
    // A1:D1 merged; the file keeps left on A1 and right on D1, as Excel writes it
    const body = print(
      worksheet(3, 6, [[0, 0, 1, 4]], { '0:0': { l: { s: 1 } }, '0:3': { r: { s: 1 } } }),
      {},
    )
    const css = shadowOf(body, 'R0C0')
    expect(css).toContain('inset 0.75pt 0 0 #000000')
    expect(css).toContain('inset -0.75pt 0 0 #000000')
  })

  it('draws the bottom border stored on the last row of a tall merge', () => {
    const body = print(worksheet(6, 3, [[0, 0, 3, 1]], { '2:0': { b: { s: 1 } } }), {})
    expect(shadowOf(body, 'R0C0')).toContain('inset 0 -0.75pt 0 #000000')
  })

  it('keeps a border the anchor alone declares', () => {
    const body = print(worksheet(3, 6, [[0, 0, 1, 4]], { '0:0': { r: { s: 1 }, b: { s: 1 } } }), {})
    const css = shadowOf(body, 'R0C0')
    expect(css).toContain('inset -0.75pt 0 0 #000000')
    expect(css).toContain('inset 0 -0.75pt 0 #000000')
  })

  it('keeps the far borders when the merge ends in a hidden column or row', () => {
    const body = print(
      worksheet(
        6,
        6,
        [[0, 0, 3, 4]],
        { '0:3': { r: { s: 1 } }, '2:0': { b: { s: 1 } } },
        { rows: [2], columns: [3] },
      ),
      {},
    )
    const css = shadowOf(body, 'R0C0')
    expect(css).toContain('inset -0.75pt 0 0 #000000')
    expect(css).toContain('inset 0 -0.75pt 0 #000000')
  })

  it('does not take a hidden inner cell\u2019s border when the merge goes on past the printed area', () => {
    // A1:F1 merged, A1:C1 printed, D hidden with a right border, E:F visible but not printed
    const body = print(
      worksheet(3, 8, [[0, 0, 1, 6]], { '0:3': { r: { s: 1 } } }, { columns: [3] }),
      {},
      'A1:C3',
    )
    expect(shadowOf(body, 'R0C0')).not.toContain('inset -0.75pt 0 0')
  })

  it('leaves the merge open where its last cell has no border', () => {
    const body = print(worksheet(3, 6, [[0, 0, 1, 4]], { '0:0': { l: { s: 1 } } }), {})
    expect(shadowOf(body, 'R0C0')).not.toContain('inset -0.75pt 0 0')
  })
})
