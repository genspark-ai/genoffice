import { describe, it, expect } from 'vitest'
import {
  addTable,
  createBlankPptx,
  DEFAULT_CELL_MARGINS_EMU,
  openPptx,
  savePptx,
  setTableCellMargins,
} from '../src/index'
import type { TableElement } from '../src/types'

async function tableSlide() {
  const opened = await openPptx(await createBlankPptx())
  const r = addTable(opened, 0, {
    rows: 2,
    cols: 2,
    offset: { x: 0, y: 0, cx: 2000000, cy: 800000 },
  })!
  const table = r.slide.elements.find((e) => e.id === r.elementId) as TableElement
  return { opened, slide: r.slide, table }
}
const insets = (t: TableElement) => t.rows.map((row) => row.map((c) => c.text?.insets))
const NARROW = { l: 45720, r: 45720, t: 45720, b: 45720 }

describe('setTableCellMargins', () => {
  it('writes the four margins on the cells given and nowhere else, and the file reads back', async () => {
    const { opened, slide, table } = await tableSlide()
    expect(insets(table).flat()).toEqual(Array(4).fill(DEFAULT_CELL_MARGINS_EMU))
    expect(
      setTableCellMargins(
        slide,
        table.id,
        [
          { row: 0, col: 0 },
          { row: 1, col: 1 },
        ],
        NARROW,
      ),
    ).toBe(true)
    expect(
      table.anchor.originalXml.match(
        /<a:tcPr marL="45720" marR="45720" marT="45720" marB="45720"/g,
      ),
    ).toHaveLength(2)
    expect(insets(table)).toEqual([
      [NARROW, DEFAULT_CELL_MARGINS_EMU],
      [DEFAULT_CELL_MARGINS_EMU, NARROW],
    ])

    const again = await openPptx(await savePptx(opened))
    const reread = again.deck.slides[0]!.elements.find((e) => e.type === 'table') as TableElement
    expect(insets(reread)).toEqual(insets(table))
  })

  it('replaces margins a cell already states and keeps its other tcPr attributes and fill', async () => {
    const { slide, table } = await tableSlide()
    table.anchor.originalXml = table.anchor.originalXml.replace(
      /<a:tcPr[^>]*\/>|<a:tcPr[^>]*>[\s\S]*?<\/a:tcPr>/,
      '<a:tcPr marL="1" marT="2" anchor="ctr"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:tcPr>',
    )
    const wide = { l: 137160, r: 137160, t: 137160, b: 137160 }
    expect(setTableCellMargins(slide, table.id, [{ row: 0, col: 0 }], wide)).toBe(true)
    expect(table.anchor.originalXml).toContain(
      '<a:tcPr marL="137160" marR="137160" marT="137160" marB="137160" anchor="ctr"><a:solidFill><a:srgbClr val="FF0000"/>',
    )
  })

  it('null takes the margins away, which is the default again; None is four zeros', async () => {
    const { slide, table } = await tableSlide()
    const cell = [{ row: 0, col: 1 }]
    setTableCellMargins(slide, table.id, cell, { l: 0, r: 0, t: 0, b: 0 })
    expect(table.anchor.originalXml).toContain('marL="0" marR="0" marT="0" marB="0"')
    expect(table.rows[0]![1]!.text?.insets).toEqual({ l: 0, r: 0, t: 0, b: 0 })
    expect(setTableCellMargins(slide, table.id, cell, null)).toBe(true)
    expect(table.anchor.originalXml).not.toMatch(/mar[LRTB]=/)
    expect(table.rows[0]![1]!.text?.insets).toEqual(DEFAULT_CELL_MARGINS_EMU)
  })

  it('a side left out keeps what each cell has', async () => {
    const { slide, table } = await tableSlide()
    setTableCellMargins(slide, table.id, [{ row: 0, col: 0 }], {
      l: 1000,
      r: 2000,
      t: 3000,
      b: 4000,
    })
    const both = [
      { row: 0, col: 0 },
      { row: 0, col: 1 },
    ]
    expect(setTableCellMargins(slide, table.id, both, { t: 0 })).toBe(true)
    expect(table.rows[0]!.map((c) => c.text?.insets)).toEqual([
      { l: 1000, r: 2000, t: 0, b: 4000 },
      { ...DEFAULT_CELL_MARGINS_EMU, t: 0 },
    ])
    expect(table.anchor.originalXml).toContain('marL="1000" marR="2000" marT="0" marB="4000"')
    expect(table.anchor.originalXml).toContain('marL="91440" marR="91440" marT="0" marB="45720"')
  })

  it('refuses a cell that is not there, a non-table, and an empty list', async () => {
    const { slide, table } = await tableSlide()
    const before = table.anchor.originalXml
    expect(
      setTableCellMargins(
        slide,
        table.id,
        [
          { row: 0, col: 0 },
          { row: 5, col: 0 },
        ],
        NARROW,
      ),
    ).toBe(false)
    expect(setTableCellMargins(slide, table.id, [], NARROW)).toBe(false)
    expect(setTableCellMargins(slide, 'e_nope', [{ row: 0, col: 0 }], NARROW)).toBe(false)
    expect(table.anchor.originalXml).toBe(before)
  })
})
