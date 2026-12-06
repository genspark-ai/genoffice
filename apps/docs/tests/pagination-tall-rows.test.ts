/**
 * Table rows at a page's foot, as Word lays them out: before Word 2013 layout
 * a row splits at any line; a can't-split row taller than a page moves to a new
 * page when it starts below text and splits where the page ends; a row part
 * that starts a page splits its opening paragraph where the lines fall.
 */
import { describe, expect, it } from 'vitest'
import { computeSectionedSlicesF2 } from '../src/renderer/pagination'
import type { BlockBox, TableRowBox } from '../src/renderer/pagination-types'

const table = (top: number, rows: TableRowBox[], extra?: Partial<BlockBox>): BlockBox => ({
  top,
  height: rows.reduce((s, r) => s + r.height, 0),
  tableRows: rows,
  ...extra,
})

describe('rows at the foot of a page, as in Word', () => {
  it("a can't-split row taller than a page starts a new page and splits where it ends", () => {
    const blocks = [
      { top: 0, height: 100 },
      table(100, [{ height: 300, cutYs: [100, 200], cantSplit: true }]),
    ]
    const slices = computeSectionedSlicesF2(
      blocks,
      [{ contentHeight: 200, forceBreak: false }],
      400,
    )
    expect(slices.map((s) => s.start)).toEqual([0, 100, 300])
  })

  it("a can't-split row that fits a page still moves whole", () => {
    const blocks = [
      { top: 0, height: 100 },
      table(100, [{ height: 150, cutYs: [50, 100], cantSplit: true }]),
    ]
    const slices = computeSectionedSlicesF2(
      blocks,
      [{ contentHeight: 200, forceBreak: false }],
      250,
    )
    expect(slices.map((s) => s.start)).toEqual([0, 100])
  })

  it("a can't-split row taller than a page at a page's top splits there", () => {
    const blocks = [table(0, [{ height: 300, cutYs: [100, 200], cantSplit: true }])]
    const slices = computeSectionedSlicesF2(
      blocks,
      [{ contentHeight: 200, forceBreak: false }],
      300,
    )
    expect(slices.map((s) => s.start)).toEqual([0, 200])
  })

  // before Word 2013 layout a row splits at any line, no widow/orphan
  // control in its cells; GenOffice gates the in-cell rule on modernTableHeaders
  it('before Word 2013 layout a lone first line of a cell stays at the page foot', () => {
    const lines: Array<[number, number]> = [
      [0, 20],
      [20, 40],
      [40, 60],
    ]
    const cell = { lines, paraOf: [0, 0, 0], childOf: [0, 0, 0], alignDy: 0, alignFrac: 0 }
    const row: TableRowBox = { height: 60, cutYs: [20, 40], cells: [cell] }
    const blocks = [{ top: 0, height: 170 }, table(170, [row])]
    const legacy = computeSectionedSlicesF2(
      blocks,
      [{ contentHeight: 200, forceBreak: false }],
      230,
    )
    expect(legacy.map((s) => s.start)).toEqual([0, 190])
    const modern = computeSectionedSlicesF2(
      [blocks[0], table(170, [row], { modernTableHeaders: true })],
      [{ contentHeight: 200, forceBreak: false }],
      230,
      { rowSplits: [] },
    )
    // Word 2013+: a lone first line does not stay; the paragraph moves on
    expect(modern.map((s) => s.start)).toEqual([0, 170])
  })
})

// a row whose part starts a page splits its opening
// paragraph where the lines fall (three lines with room for two split two and
// one) instead of running off the page
describe('a row part that starts a page', () => {
  it('splits a three-line opening paragraph two and one at the page foot', () => {
    const lines: Array<[number, number]> = [
      [0, 20],
      [20, 40],
      [40, 60],
    ]
    const cell = { lines, paraOf: [0, 0, 0], childOf: [0, 0, 0], alignDy: 0, alignFrac: 0 }
    const row: TableRowBox = { height: 60, cutYs: [20, 40], cells: [cell] }
    const out = { rowSplits: [] }
    const slices = computeSectionedSlicesF2(
      [table(0, [row], { modernTableHeaders: true })],
      [{ contentHeight: 50, forceBreak: false }],
      60,
      out,
    )
    expect(slices.map((s) => [s.start, s.end])).toEqual([
      [0, 40],
      [40, 60],
    ])
  })
})
