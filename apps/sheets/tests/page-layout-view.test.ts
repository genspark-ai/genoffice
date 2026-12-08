import { describe, expect, it } from 'vitest'

import { pageGrid, parseCellRef, rulerTicks } from '../src/renderer/page-layout-view'

const page = (area: number, rowStart: number, colStart: number) => ({
  area,
  rowStart,
  rowEnd: rowStart + 9,
  colStart,
  colEnd: colStart + 4,
})

describe('pageGrid', () => {
  it('lays pages out as the grid they cut the sheet into', () => {
    // Excel's default order runs down, then over: A1, A11, F1, F11
    const pages = [page(0, 0, 0), page(0, 10, 0), page(0, 0, 5), page(0, 10, 5)]
    expect(pageGrid(pages)).toEqual([
      { row: 1, column: 1 },
      { row: 2, column: 1 },
      { row: 1, column: 2 },
      { row: 2, column: 2 },
    ])
  })

  it('puts a second print area below the first', () => {
    const pages = [page(0, 0, 0), page(0, 10, 0), page(1, 40, 2)]
    expect(pageGrid(pages).map((cell) => cell.row)).toEqual([1, 2, 3])
    expect(pageGrid(pages)[2]!.column).toBe(1)
  })
})

describe('rulerTicks', () => {
  it('numbers inches from the margin, in both directions', () => {
    // a 8.5in page with a 0.75in margin
    const ticks = rulerTicks('in', 8.5, 0.75)
    const majors = ticks.filter((tick) => tick.major)
    expect(majors[0]).toEqual({ atIn: 0.75, major: true })
    expect(majors[1]).toEqual({ atIn: 1.75, major: true, label: '1' })
    expect(majors.at(-1)?.label).toBe('7')
    // the minor ticks go into the margin too, at quarter inches
    expect(ticks[0]!.atIn).toBeCloseTo(0, 5)
    expect(ticks.some((tick) => tick.atIn < 0 || tick.atIn > 8.5 + 1e-9)).toBe(false)
  })

  it('reads in centimetres with half-centimetre ticks', () => {
    const ticks = rulerTicks('cm', 21 / 2.54, 2 / 2.54)
    const labels = ticks.filter((tick) => tick.label).map((tick) => tick.label)
    // 2 cm of margin read 2, 1, then the printable area starts again at 1
    expect(labels.slice(0, 3)).toEqual(['2', '1', '1'])
    expect(labels).toContain('19')
    const step = ticks[1]!.atIn - ticks[0]!.atIn
    expect(step).toBeCloseTo(0.5 / 2.54, 6)
  })

  it('labels millimetres every ten', () => {
    const labels = rulerTicks('mm', 2, 0)
      .filter((tick) => tick.label)
      .map((tick) => tick.label)
    expect(labels.slice(0, 3)).toEqual(['10', '20', '30'])
  })
})

describe('parseCellRef', () => {
  it('reads a page cell element', () => {
    expect(parseCellRef('12:3')).toEqual({ row: 12, column: 3 })
    expect(parseCellRef('x')).toBeNull()
    expect(parseCellRef(null)).toBeNull()
  })
})
