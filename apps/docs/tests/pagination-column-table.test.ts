// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import {
  columnTableShape,
  measureTableGrid,
  trackGrid,
  type TableColumn,
  type TableGridSize,
  type TablePage,
} from '../src/renderer/pagination-column-table'
import { cloneBlockHtml } from '../src/renderer/preview-canvas-snapshot'
import type { BlockBox } from '../src/renderer/pagination-types'

const PAGE_GAP = 200
const COLUMN = 300

const column = (page: number, index: number, start: number, end: number): TableColumn => ({
  start,
  end,
  widthPx: 250,
  dx: index * 300,
  page,
  region: 0,
  index,
  topPx: 0,
  headerPx: 0,
})

/** a page of two full columns */
const page = (start: number, gapPx?: number): TablePage => ({
  start,
  usedPx: COLUMN,
  physPx: COLUMN,
  headerPx: 0,
  gapPx,
})

const tableAt = (top: number, rows: number, height = 50): BlockBox => ({
  top,
  height: rows * height,
  tableRows: Array.from({ length: rows }, () => ({ height })),
})

const grid = (cells: TableGridSize['cells'] = []): TableGridSize => ({
  widthPx: 240,
  colsPx: [120, 120],
  cells,
})

describe('trackGrid', () => {
  it('evenly spaced columns are the tracks', () => {
    expect(trackGrid([0])).toEqual({ pitch: 0, count: 1, at: [0] })
    expect(trackGrid([0, 300, 600])).toEqual({ pitch: 300, count: 3, at: [0, 1, 2] })
  })

  it('columns of different widths sit on some tracks of a finer grid', () => {
    const { pitch, count, at } = trackGrid([0, 200, 500])
    expect(pitch).toBe(100)
    expect(at).toEqual([0, 2, 5])
    expect(count).toBe(6)
    const odd = [0, 187.3, 411.9]
    const g = trackGrid(odd)
    odd.forEach((x, i) => expect(Math.abs(g.at[i] * g.pitch - x)).toBeLessThan(1))
  })
})

describe('columnTableShape', () => {
  it('a table that stays in its column takes no shape', () => {
    const cols = [column(0, 0, 0, 300), column(0, 1, 300, 600)]
    expect(columnTableShape(tableAt(100, 4), cols, 0, [page(0)], grid)).toBeNull()
  })

  it('the rows below the seam open the next column at its top', () => {
    const cols = [column(0, 0, 0, 300), column(0, 1, 300, 500)]
    const placed = columnTableShape(tableAt(200, 6), cols, 0, [page(0)], grid)!
    const { shape } = placed
    expect(shape.parts).toEqual([{ row: 2, breaks: 1, offsetPx: 2, headerPx: 0 }])
    expect(shape.tracks).toBe(2)
    expect(shape.trackWidthPx + shape.trackGapPx).toBe(300)
    // the container starts at the page's top, the first row where it was
    expect(placed.dy + shape.leadPx).toBe(0)
    // the flow below keeps the measured height
    expect(shape.flowPx).toBe(300)
    expect(shape.endPx).toBe(2 + 200)
    // every part fits its track
    expect(shape.trackHeightPx).toBeGreaterThanOrEqual(shape.leadPx + 100)
  })

  it('over a page turn the next page is a row of tracks, one page pitch below', () => {
    const cols = [
      column(0, 0, 0, 300),
      column(0, 1, 300, 600),
      column(1, 0, 600, 900),
      column(1, 1, 900, 950),
    ]
    const pages = [page(0), page(600, PAGE_GAP)]
    const { shape } = columnTableShape(tableAt(200, 15), cols, 0, pages, grid)!
    expect(shape.parts.map((p) => [p.row, p.breaks, p.turnPage])).toEqual([
      [2, 1, undefined],
      [8, 1, 1],
      [14, 1, undefined],
    ])
    expect(shape.trackHeightPx).toBe(COLUMN + PAGE_GAP)
    // the page gap sits right above the page's first row
    expect(shape.parts[1].gapTopPx).toBe(2 + COLUMN)
    expect(shape.parts[1].offsetPx).toBe(2)
    expect(shape.flowPx).toBe(15 * 50 + PAGE_GAP)
  })

  it('without a page gap in the table, or with a turn inside a row, there is no shape', () => {
    const cols = [column(0, 1, 0, 300), column(1, 0, 300, 600)]
    expect(columnTableShape(tableAt(200, 6), cols, 0, [page(0), page(300)], grid)).toBeNull()
    const inRow = [column(0, 1, 0, 270), column(1, 0, 270, 600)]
    expect(
      columnTableShape(tableAt(200, 6), inRow, 0, [page(0), page(270, PAGE_GAP)], grid),
    ).toBeNull()
  })

  it('a column left empty between two parts is skipped', () => {
    const cols = [column(0, 0, 0, 300), column(0, 1, 300, 300), column(0, 2, 300, 600)]
    const { shape } = columnTableShape(tableAt(200, 6), cols, 0, [page(0)], grid)!
    expect(shape.parts).toHaveLength(1)
    expect(shape.parts[0]).toMatchObject({ row: 2 })
    // two tracks on, or the last of the tracks the table uses
    expect(shape.parts[0].breaks).toBe(shape.tracks - 1)
  })

  it('a merged cell goes on below the break it crosses', () => {
    const el = document.createElement('td')
    el.style.backgroundColor = 'rgb(255, 0, 0)'
    document.body.append(el)
    const cells = [
      { row: 1, col: 0, rowSpan: 3, colSpan: 1, el },
      { row: 1, col: 1, rowSpan: 1, colSpan: 1, el },
    ]
    const cols = [column(0, 0, 0, 300), column(0, 1, 300, 500)]
    const { shape } = columnTableShape(tableAt(200, 6), cols, 0, [page(0)], () => grid(cells))!
    // rows 2 and 3 of the cell are below the break at row 2
    expect(shape.fills.map((f) => [f.row, f.cell])).toEqual([
      [2, 0],
      [3, 0],
    ])
    expect(shape.fills[0].css).toContain('rgb(255, 0, 0)')
    expect(shape.fills[0].css).toContain('border-top')
    expect(shape.fills[1].css).toContain('border-bottom')
    el.remove()
  })
})

describe('measureTableGrid', () => {
  it('reads the grid places of merged cells and skips page gap rows', () => {
    const table = document.createElement('table')
    table.innerHTML =
      '<tbody><tr><td rowspan="2">a</td><td colspan="2">b</td></tr>' +
      '<tr class="page-gap"><td colspan="3"></td></tr>' +
      '<tr><td>c</td><td>d</td></tr></tbody>'
    const widths: Record<string, number> = { a: 50, b: 150, c: 60, d: 90 }
    table.getBoundingClientRect = () => ({ width: 200 }) as DOMRect
    table.querySelectorAll('td').forEach((td) => {
      td.getBoundingClientRect = () => ({ width: widths[td.textContent ?? ''] ?? 0 }) as DOMRect
    })
    const size = measureTableGrid(table, 1)!
    expect(size.colsPx).toEqual([50, 60, 90])
    expect(size.cells.map((c) => [c.row, c.col, c.rowSpan, c.colSpan])).toEqual([
      [0, 0, 2, 1],
      [0, 1, 1, 2],
      [1, 1, 1, 1],
      [1, 2, 1, 1],
    ])
  })
})

describe('cloneBlockHtml', () => {
  it('the print copy of a table painted through columns holds its rows only', () => {
    const table = document.createElement('table')
    const body = document.createElement('tbody')
    const row = (cls: string, cells: string) => {
      const tr = document.createElement('tr')
      tr.className = cls
      tr.innerHTML = cells
      body.append(tr)
      return tr
    }
    const div = (cls: string) => Object.assign(document.createElement('div'), { className: cls })
    row('', '<td rowspan="4" data-base-rowspan="2">a</td><td>b</td>')
    body.append(div('doc-col-rows-end'))
    row('doc-col-seam doc-col-seam-end page-repeat-header', '<td></td>')
    row('doc-col-seam doc-col-seam-open page-repeat-header', '<td></td>')
    row('', '<td>c</td>').prepend(div('doc-col-fill'))
    table.append(body)
    const copy = document.createElement('div')
    copy.innerHTML = cloneBlockHtml(table)
    expect(copy.querySelectorAll('div')).toHaveLength(0)
    expect(Array.from(copy.querySelectorAll('tr'), (tr) => tr.textContent)).toEqual(['ab', 'c'])
    expect(copy.querySelector('td')!.rowSpan).toBe(2)
  })
})
