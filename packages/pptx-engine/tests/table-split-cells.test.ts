import { describe, it, expect } from 'vitest'
import {
  addTable,
  createBlankPptx,
  mergeTableCells,
  openPptx,
  savePptx,
  setTableCellVert,
} from '../src/index'
import { splitTableCellsXml } from '../src/table-split'
import { validatePptx, xmllintAvailable } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import type { TableElement } from '../src/types'

async function tableSlide(rows = 2, cols = 2) {
  const opened = await openPptx(await createBlankPptx())
  const r = addTable(opened, 0, {
    rows,
    cols,
    offset: { x: 0, y: 0, cx: 2000000, cy: 800000 },
  })!
  const table = r.slide.elements.find((e) => e.id === r.elementId) as TableElement
  return { opened, slide: r.slide, table }
}
const tableOf = (slide: { elements: Array<{ type: string }> }) =>
  slide.elements.find((e) => e.type === 'table') as TableElement
/** each cell as its spans, `x` for a covered one */
const shape = (t: TableElement) =>
  t.rows.map((row) =>
    row.map((c) => (c.merged ? 'x' : `${c.gridSpan ?? 1}x${c.rowSpan ?? 1}`)).join(' '),
  )
const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0)

describe('Split Cells', () => {
  it('divides a plain cell into two columns: the column is halved and the other rows span both halves', async () => {
    const { opened, table } = await tableSlide()
    const width = sum(table.colWidths)
    const r = mergeTableCells(opened, 0, table.id, {
      kind: 'split',
      row: 0,
      col: 0,
      cols: 2,
      rows: 1,
    })!
    const t = tableOf(r.slide)
    expect(shape(t)).toEqual(['1x1 1x1 1x1', '2x1 x 1x1'])
    expect(t.colWidths).toHaveLength(3)
    expect(sum(t.colWidths)).toBe(width)
    expect(t.colWidths[0]! + t.colWidths[1]!).toBe(table.colWidths[0])
    expect(t.anchor.originalXml).toContain('hMerge="1"')

    const again = await openPptx(await savePptx(opened))
    expect(shape(tableOf(again.deck.slides[0]!))).toEqual(shape(t))
  })

  it('divides a plain cell into rows: the row is shared out and the rest of the row spans the pieces', async () => {
    const { opened, table } = await tableSlide()
    const height = sum(table.rowHeights)
    const r = mergeTableCells(opened, 0, table.id, {
      kind: 'split',
      row: 1,
      col: 1,
      cols: 1,
      rows: 3,
    })!
    const t = tableOf(r.slide)
    expect(shape(t)).toEqual(['1x1 1x1', '1x3 1x1', 'x 1x1', 'x 1x1'])
    expect(sum(t.rowHeights)).toBe(height)
    expect(t.anchor.originalXml.match(/vMerge="1"/g)).toHaveLength(2)
  })

  it('keeps the text in the first piece and gives the new pieces its font', async () => {
    const { opened, table } = await tableSlide()
    table.anchor.originalXml = table.anchor.originalXml.replace(
      /<a:p>[\s\S]*?<\/a:p>|<a:p\/>/,
      '<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="2400" b="1"/><a:t>Head</a:t></a:r></a:p>',
    )
    const r = mergeTableCells(opened, 0, table.id, {
      kind: 'split',
      row: 0,
      col: 0,
      cols: 2,
      rows: 2,
    })!
    const xml = tableOf(r.slide).anchor.originalXml
    expect(xml.match(/<a:t>Head<\/a:t>/g)).toHaveLength(1)
    expect(
      xml.match(/<a:p><a:pPr algn="ctr"\/><a:endParaRPr lang="en-US" sz="2400" b="1"\/><\/a:p>/g)
        ?.length,
    ).toBeGreaterThanOrEqual(3)
    expect(shape(tableOf(r.slide))).toEqual(['1x1 1x1 1x2', '1x1 1x1 x', '2x1 x 1x1'])
  })

  it('shares a merged cell out over the grid cells it already has before making new ones', async () => {
    const { opened, table } = await tableSlide(2, 3)
    const merged = mergeTableCells(opened, 0, table.id, {
      kind: 'merge-range',
      row: 0,
      col: 0,
      row2: 0,
      col2: 2,
    })!
    const two = mergeTableCells(opened, 0, merged.elementId, {
      kind: 'split',
      row: 0,
      col: 0,
      cols: 2,
      rows: 1,
    })!
    expect(shape(tableOf(two.slide))).toEqual(['2x1 x 1x1', '1x1 1x1 1x1'])
    const four = mergeTableCells(opened, 0, two.elementId, {
      kind: 'split',
      row: 0,
      col: 0,
      cols: 4,
      rows: 1,
    })!
    const t = tableOf(four.slide)
    expect(shape(t)).toEqual(['1x1 1x1 1x1 1x1 1x1', '2x1 x 2x1 x 1x1'])
    expect(sum(t.colWidths)).toBe(sum(table.colWidths))
  })

  it('splits every cell given, following the columns the earlier splits added', async () => {
    const { opened, table } = await tableSlide()
    const r = mergeTableCells(opened, 0, table.id, {
      kind: 'split',
      row: 0,
      col: 0,
      cols: 2,
      rows: 1,
      cells: [
        { row: 0, col: 0 },
        { row: 0, col: 1 },
        { row: 1, col: 0 },
      ],
    })!
    expect(shape(tableOf(r.slide))).toEqual(['1x1 1x1 1x1 1x1', '1x1 1x1 2x1 x'])
  })

  it('refuses a covered cell, a split that changes nothing and a table past 75 columns', async () => {
    const { table } = await tableSlide()
    const xml = table.anchor.originalXml
    expect(splitTableCellsXml(xml, [{ row: 0, col: 0 }], 1, 1)).toBeNull()
    expect(splitTableCellsXml(xml, [{ row: 5, col: 0 }], 2, 1)).toBeNull()
    expect(splitTableCellsXml(xml, [{ row: 0, col: 0 }], 75, 1)).toBeNull()
    const split = splitTableCellsXml(xml, [{ row: 0, col: 0 }], 2, 1)!
    expect(splitTableCellsXml(split, [{ row: 1, col: 1 }], 2, 1)).toBeNull()
  })

  it('still un-merges a merged cell when no counts are given', async () => {
    const { opened, table } = await tableSlide()
    const merged = mergeTableCells(opened, 0, table.id, { kind: 'merge-right', row: 0, col: 0 })!
    const r = mergeTableCells(opened, 0, merged.elementId, { kind: 'split', row: 0, col: 0 })!
    expect(shape(tableOf(r.slide))).toEqual(['1x1 1x1', '1x1 1x1'])
  })
})

describe('cell text direction', () => {
  it('writes tcPr vert on the cells given, reads it back, and Horizontal takes it away', async () => {
    const { opened, slide, table } = await tableSlide()
    expect(setTableCellVert(slide, table.id, [{ row: 0, col: 1 }], 'vert270')).toBe(true)
    expect(table.anchor.originalXml.match(/<a:tcPr vert="vert270"/g)).toHaveLength(1)
    expect(table.rows[0]![1]!.text?.vert).toBe('vert270')

    const again = await openPptx(await savePptx(opened))
    const reread = tableOf(again.deck.slides[0]!)
    expect(reread.rows.map((row) => row.map((c) => c.text?.vert))).toEqual([
      [undefined, 'vert270'],
      [undefined, undefined],
    ])

    expect(setTableCellVert(slide, table.id, [{ row: 0, col: 1 }], 'horz')).toBe(true)
    expect(table.anchor.originalXml).not.toContain('vert=')
    expect(table.rows[0]![1]!.text?.vert).toBeUndefined()
    expect(setTableCellVert(slide, table.id, [{ row: 9, col: 9 }], 'vert')).toBe(false)
  })
})

describe.skipIf(!xmllintAvailable() && !process.env.CI)('schema', () => {
  it('a table with split cells and turned text validates', async () => {
    const { opened, table } = await tableSlide(2, 3)
    const merged = mergeTableCells(opened, 0, table.id, { kind: 'merge-down', row: 0, col: 2 })!
    const split = mergeTableCells(opened, 0, merged.elementId, {
      kind: 'split',
      row: 0,
      col: 0,
      cols: 3,
      rows: 2,
      cells: [
        { row: 0, col: 0 },
        { row: 1, col: 1 },
        { row: 0, col: 2 },
      ],
    })!
    const cells = [
      { row: 0, col: 0 },
      { row: 1, col: 1 },
    ]
    expect(setTableCellVert(split.slide, split.elementId, cells, 'wordArtVert')).toBe(true)
    expect(await validatePptx(await savePptx(opened))).toEqual([])
    const t = tableOf((await openPptx(await savePptx(opened))).deck.slides[0]!)
    // every row still has one tc per grid column
    expect(t.rows.every((row) => row.length === t.colWidths.length)).toBe(true)
  })
})
