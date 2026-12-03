/** Row and column insert/delete on tables with merged cells. */
import { describe, it, expect } from 'vitest'
import {
  addTable,
  createBlankPptx,
  editTableCellText,
  editTableStructure,
  mergeTableCells,
  openPptx,
  savePptx,
  type OpenedPptx,
} from '../src/index'
import { tableStructureXml, type TableStructureOp } from '../src/table-structure'
import { validatePptx, xmllintAvailable } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import type { TableElement } from '../src/types'

const tableOf = (slide: { elements: Array<{ type: string }> }) =>
  slide.elements.find((e) => e.type === 'table') as TableElement
/** each cell as its spans, `x` for a covered one */
const shape = (t: TableElement) =>
  t.rows.map((row) =>
    row.map((c) => (c.merged ? 'x' : `${c.gridSpan ?? 1}x${c.rowSpan ?? 1}`)).join(' '),
  )
const texts = (t: TableElement) =>
  t.rows.map((row) =>
    row.map((c) => c.text?.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('')),
  )
const trs = (xml: string) => xml.match(/<a:tr[\s>][\s\S]*?<\/a:tr>/g) ?? []
const tcs = (tr: string) => tr.match(/<a:tc[\s>][\s\S]*?<\/a:tc>/g) ?? []
/** each cell's open tag, attributes in name order */
const opens = (tr: string) =>
  tcs(tr).map((tc) => {
    const attrs = /^<a:tc([^>]*)>/.exec(tc)![1]!.trim()
    return ['<a:tc', ...attrs.split(/\s+/).filter(Boolean).sort()].join(' ') + '>'
  })

/** rows x cols table, every cell holding "r,c", with (r1,c1)-(r2,c2) merged */
async function merged(rows: number, cols: number, area: [number, number, number, number]) {
  const opened = await openPptx(await createBlankPptx())
  const added = addTable(opened, 0, {
    rows,
    cols,
    offset: { x: 0, y: 0, cx: 3000000, cy: 1200000 },
  })!
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      editTableCellText(added.slide, added.elementId, r, c, [{ runs: [{ text: `${r},${c}` }] }])
    }
  }
  // the range merge folds the covered cells' text into the anchor; keep the anchor's own only
  const [row, col, row2, col2] = area
  for (let r = row; r <= row2; r++) {
    for (let c = col; c <= col2; c++) {
      if (r !== row || c !== col) editTableCellText(added.slide, added.elementId, r, c, [])
    }
  }
  const m = mergeTableCells(opened, 0, added.elementId, {
    kind: 'merge-range',
    row,
    col,
    row2,
    col2,
  })!
  return { opened, table: tableOf(m.slide) }
}
const run = (opened: OpenedPptx, table: TableElement, op: TableStructureOp) =>
  tableOf(editTableStructure(opened, 0, table.id, op)!.slide)

describe('insert row in a table with merged cells', () => {
  it('a row inside a vertical merge joins it: the span grows and the new cell is a continuation', async () => {
    const { opened, table } = await merged(3, 3, [0, 0, 1, 0])
    const height = table.transform.offset.cy
    const t = run(opened, table, { kind: 'insert-row', index: 0 })
    expect(shape(t)).toEqual(['1x3 1x1 1x1', 'x 1x1 1x1', 'x 1x1 1x1', '1x1 1x1 1x1'])
    expect(texts(t)[0]).toEqual(['0,0', '0,1', '0,2'])
    expect(texts(t)[2]).toEqual(['', '1,1', '1,2'])
    const rows = trs(t.anchor.originalXml)
    expect(opens(rows[0]!)[0]).toBe('<a:tc rowSpan="3">')
    expect(opens(rows[1]!)).toEqual(['<a:tc vMerge="1">', '<a:tc>', '<a:tc>'])
    expect(t.transform.offset.cy).toBe(height + table.rowHeights[0]!)
    // above the continuation row is the same place
    const again = await merged(3, 3, [0, 0, 1, 0])
    const above = run(again.opened, again.table, { kind: 'insert-row', index: 1, before: true })
    expect(shape(above)).toEqual(shape(t))
  })

  it('a row at the top or bottom edge of a vertical merge stays out of it', async () => {
    const top = await merged(3, 3, [1, 0, 2, 0])
    const above = run(top.opened, top.table, { kind: 'insert-row', index: 1, before: true })
    expect(shape(above)).toEqual(['1x1 1x1 1x1', '1x1 1x1 1x1', '1x2 1x1 1x1', 'x 1x1 1x1'])
    expect(opens(trs(above.anchor.originalXml)[1]!)).toEqual(['<a:tc>', '<a:tc>', '<a:tc>'])
    expect(texts(above)[1]).toEqual(['', '', ''])

    const bottom = await merged(3, 3, [0, 0, 1, 0])
    const below = run(bottom.opened, bottom.table, { kind: 'insert-row', index: 1 })
    expect(shape(below)).toEqual(['1x2 1x1 1x1', 'x 1x1 1x1', '1x1 1x1 1x1', '1x1 1x1 1x1'])
    expect(opens(trs(below.anchor.originalXml)[2]!)).toEqual(['<a:tc>', '<a:tc>', '<a:tc>'])
  })

  it('a row through a block merge is covered across the whole block', async () => {
    const { opened, table } = await merged(3, 3, [0, 0, 1, 1])
    const t = run(opened, table, { kind: 'insert-row', index: 0 })
    expect(shape(t)).toEqual(['2x3 x 1x1', 'x x 1x1', 'x x 1x1', '1x1 1x1 1x1'])
    const rows = trs(t.anchor.originalXml)
    expect(opens(rows[0]!).slice(0, 2)).toEqual([
      '<a:tc gridSpan="2" rowSpan="3">',
      '<a:tc hMerge="1" rowSpan="3">',
    ])
    expect(opens(rows[1]!)).toEqual([
      '<a:tc gridSpan="2" vMerge="1">',
      '<a:tc hMerge="1" vMerge="1">',
      '<a:tc>',
    ])
  })

  it('a row beside a merge it does not cross is made of plain cells', async () => {
    const { opened, table } = await merged(3, 3, [1, 0, 1, 1])
    const t = run(opened, table, { kind: 'insert-row', index: 1 })
    expect(shape(t)).toEqual(['1x1 1x1 1x1', '2x1 x 1x1', '1x1 1x1 1x1', '1x1 1x1 1x1'])
    const block = await merged(3, 3, [0, 0, 1, 1])
    const under = run(block.opened, block.table, { kind: 'insert-row', index: 1 })
    expect(shape(under)).toEqual(['2x2 x 1x1', 'x x 1x1', '1x1 1x1 1x1', '1x1 1x1 1x1'])
    expect(opens(trs(under.anchor.originalXml)[2]!)).toEqual(['<a:tc>', '<a:tc>', '<a:tc>'])
  })

  it('a new cell under a merge looks like the merged cell, not like the cell it covers', async () => {
    const { table } = await merged(2, 2, [0, 0, 1, 0])
    const xml = table.anchor.originalXml.replace(
      /(<a:tc rowSpan="2">[\s\S]*?)<a:tcPr(\/?)>/,
      '$1<a:tcPr anchor="b"$2>',
    )
    const row = trs(tableStructureXml(xml, { kind: 'insert-row', index: 1 })!.xml)[2]!
    expect(opens(row)).toEqual(['<a:tc>', '<a:tc>'])
    expect(tcs(row)[0]).toContain('<a:tcPr anchor="b"')
    expect(tcs(row)[0]).not.toContain('<a:t>')
    expect(tcs(row)[1]).not.toContain('anchor="b"')
  })
})

describe('insert column in a table with merged cells', () => {
  it('a column inside a horizontal merge joins it', async () => {
    const { opened, table } = await merged(3, 3, [0, 0, 0, 1])
    const width = table.transform.offset.cx
    const t = run(opened, table, { kind: 'insert-col', index: 0 })
    expect(shape(t)).toEqual(['3x1 x x 1x1', '1x1 1x1 1x1 1x1', '1x1 1x1 1x1 1x1'])
    const rows = trs(t.anchor.originalXml)
    expect(opens(rows[0]!)).toEqual([
      '<a:tc gridSpan="3">',
      '<a:tc hMerge="1">',
      '<a:tc hMerge="1">',
      '<a:tc>',
    ])
    expect(texts(t)[1]).toEqual(['1,0', '', '1,1', '1,2'])
    expect(t.colWidths).toHaveLength(4)
    expect(t.transform.offset.cx).toBe(width + table.colWidths[0]!)
    const again = await merged(3, 3, [0, 0, 0, 1])
    const left = run(again.opened, again.table, { kind: 'insert-col', index: 1, before: true })
    expect(shape(left)).toEqual(shape(t))
  })

  it('a column at the left or right edge of a horizontal merge stays out of it', async () => {
    const a = await merged(3, 3, [0, 1, 0, 2])
    const left = run(a.opened, a.table, { kind: 'insert-col', index: 1, before: true })
    expect(shape(left)).toEqual(['1x1 1x1 2x1 x', '1x1 1x1 1x1 1x1', '1x1 1x1 1x1 1x1'])
    const b = await merged(3, 3, [0, 0, 0, 1])
    const right = run(b.opened, b.table, { kind: 'insert-col', index: 1 })
    expect(shape(right)).toEqual(['2x1 x 1x1 1x1', '1x1 1x1 1x1 1x1', '1x1 1x1 1x1 1x1'])
    expect(opens(trs(right.anchor.originalXml)[0]!)[2]).toBe('<a:tc>')
  })

  it('a column through a block merge is covered down the whole block; one beside a vertical merge is plain', async () => {
    const { opened, table } = await merged(3, 3, [0, 0, 1, 1])
    const t = run(opened, table, { kind: 'insert-col', index: 0 })
    expect(shape(t)).toEqual(['3x2 x x 1x1', 'x x x 1x1', '1x1 1x1 1x1 1x1'])
    const rows = trs(t.anchor.originalXml)
    expect(opens(rows[0]!)[1]).toBe('<a:tc hMerge="1" rowSpan="2">')
    expect(opens(rows[1]!).slice(0, 2)).toEqual([
      '<a:tc gridSpan="3" vMerge="1">',
      '<a:tc hMerge="1" vMerge="1">',
    ])
    const v = await merged(3, 3, [0, 1, 1, 1])
    const beside = run(v.opened, v.table, { kind: 'insert-col', index: 1 })
    expect(shape(beside)).toEqual(['1x1 1x2 1x1 1x1', '1x1 x 1x1 1x1', '1x1 1x1 1x1 1x1'])
  })
})

describe('delete row in a table with merged cells', () => {
  it('deleting the anchor row hands the anchor, with its text and properties, to the next row', async () => {
    const { opened, table } = await merged(4, 3, [0, 0, 2, 0])
    table.anchor.originalXml = table.anchor.originalXml.replace(
      /(<a:tc rowSpan="3">[\s\S]*?)<a:tcPr(\/?)>/,
      '$1<a:tcPr anchor="ctr"$2>',
    )
    const anchorWas = tcs(trs(table.anchor.originalXml)[0]!)[0]!
    const t = run(opened, table, { kind: 'delete-row', index: 0 })
    expect(shape(t)).toEqual(['1x2 1x1 1x1', 'x 1x1 1x1', '1x1 1x1 1x1'])
    expect(texts(t)[0]).toEqual(['0,0', '1,1', '1,2'])
    expect(tcs(trs(t.anchor.originalXml)[0]!)[0]).toBe(
      anchorWas.replace('rowSpan="3"', 'rowSpan="2"'),
    )
    const t2 = run(opened, t, { kind: 'delete-row', index: 0 })
    expect(shape(t2)).toEqual(['1x1 1x1 1x1', '1x1 1x1 1x1'])
    expect(texts(t2)[0]).toEqual(['0,0', '2,1', '2,2'])
    expect(t2.anchor.originalXml).not.toMatch(/rowSpan|vMerge/)
    expect(t2.anchor.originalXml).toContain('<a:tcPr anchor="ctr"')
  })

  it('deleting a continuation row shrinks the span, and a span of 1 drops the attribute', async () => {
    const { opened, table } = await merged(4, 3, [0, 0, 2, 0])
    const t = run(opened, table, { kind: 'delete-row', index: 2 })
    expect(shape(t)).toEqual(['1x2 1x1 1x1', 'x 1x1 1x1', '1x1 1x1 1x1'])
    const t2 = run(opened, t, { kind: 'delete-row', index: 1 })
    expect(shape(t2)).toEqual(['1x1 1x1 1x1', '1x1 1x1 1x1'])
    expect(t2.anchor.originalXml).not.toMatch(/rowSpan|vMerge/)
    expect(texts(t2)).toEqual([
      ['0,0', '0,1', '0,2'],
      ['3,0', '3,1', '3,2'],
    ])
  })

  it('a block merge keeps its width when its anchor row or a covered row goes', async () => {
    const a = await merged(4, 3, [0, 0, 2, 1])
    const t = run(a.opened, a.table, { kind: 'delete-row', index: 0 })
    expect(shape(t)).toEqual(['2x2 x 1x1', 'x x 1x1', '1x1 1x1 1x1'])
    expect(opens(trs(t.anchor.originalXml)[0]!)).toEqual([
      '<a:tc gridSpan="2" rowSpan="2">',
      '<a:tc hMerge="1" rowSpan="2">',
      '<a:tc>',
    ])
    expect(texts(t)[0]).toEqual(['0,0', '', '1,2'])
    const t2 = run(a.opened, t, { kind: 'delete-row', index: 1 })
    expect(shape(t2)).toEqual(['2x1 x 1x1', '1x1 1x1 1x1'])
    expect(opens(trs(t2.anchor.originalXml)[0]!)).toEqual([
      '<a:tc gridSpan="2">',
      '<a:tc hMerge="1">',
      '<a:tc>',
    ])
  })

  it('a row holding a whole horizontal merge just goes', async () => {
    const { opened, table } = await merged(3, 3, [1, 0, 1, 2])
    const t = run(opened, table, { kind: 'delete-row', index: 1 })
    expect(shape(t)).toEqual(['1x1 1x1 1x1', '1x1 1x1 1x1'])
    expect(t.anchor.originalXml).not.toMatch(/gridSpan|hMerge/)
  })
})

describe('delete column in a table with merged cells', () => {
  it('deleting the anchor column hands the anchor to the next column', async () => {
    const { opened, table } = await merged(3, 4, [0, 0, 0, 2])
    const width = table.transform.offset.cx
    const t = run(opened, table, { kind: 'delete-col', index: 0 })
    expect(shape(t)).toEqual(['2x1 x 1x1', '1x1 1x1 1x1', '1x1 1x1 1x1'])
    expect(texts(t)[0]).toEqual(['0,0', '', '0,3'])
    expect(texts(t)[1]).toEqual(['1,1', '1,2', '1,3'])
    expect(t.transform.offset.cx).toBe(width - table.colWidths[0]!)
    const t2 = run(opened, t, { kind: 'delete-col', index: 0 })
    expect(shape(t2)).toEqual(['1x1 1x1', '1x1 1x1', '1x1 1x1'])
    expect(texts(t2)[0]).toEqual(['0,0', '0,3'])
    expect(t2.anchor.originalXml).not.toMatch(/gridSpan|hMerge/)
  })

  it('deleting a continuation column shrinks the span down to a plain cell', async () => {
    const { opened, table } = await merged(3, 4, [0, 0, 0, 2])
    const t = run(opened, table, { kind: 'delete-col', index: 1 })
    expect(shape(t)).toEqual(['2x1 x 1x1', '1x1 1x1 1x1', '1x1 1x1 1x1'])
    const t2 = run(opened, t, { kind: 'delete-col', index: 1 })
    expect(shape(t2)).toEqual(['1x1 1x1', '1x1 1x1', '1x1 1x1'])
    expect(t2.anchor.originalXml).not.toMatch(/gridSpan|hMerge/)
    expect(texts(t2)[0]).toEqual(['0,0', '0,3'])
  })

  it('a block merge keeps its height when its anchor column or a covered column goes', async () => {
    const a = await merged(3, 4, [0, 0, 1, 2])
    const t = run(a.opened, a.table, { kind: 'delete-col', index: 0 })
    expect(shape(t)).toEqual(['2x2 x 1x1', 'x x 1x1', '1x1 1x1 1x1'])
    const rows = trs(t.anchor.originalXml)
    expect(opens(rows[1]!).slice(0, 2)).toEqual([
      '<a:tc gridSpan="2" vMerge="1">',
      '<a:tc hMerge="1" vMerge="1">',
    ])
    const t2 = run(a.opened, t, { kind: 'delete-col', index: 1 })
    expect(shape(t2)).toEqual(['1x2 1x1', 'x 1x1', '1x1 1x1'])
    expect(opens(trs(t2.anchor.originalXml)[1]!)).toEqual(['<a:tc vMerge="1">', '<a:tc>'])
  })
})

describe('what the surgery leaves alone', () => {
  it('rows and cells it does not change keep their bytes', async () => {
    const { table } = await merged(4, 3, [1, 0, 2, 1])
    const xml = table.anchor.originalXml
    const before = trs(xml)

    const ins = trs(tableStructureXml(xml, { kind: 'insert-row', index: 1 })!.xml)
    expect(ins[0]).toBe(before[0])
    expect(ins[3]).toBe(before[2])
    expect(ins[4]).toBe(before[3])
    expect(tcs(ins[1]!)[2]).toBe(tcs(before[1]!)[2])

    const del = trs(tableStructureXml(xml, { kind: 'delete-row', index: 1 })!.xml)
    expect(del[0]).toBe(before[0])
    expect(del[2]).toBe(before[3])
    expect(tcs(del[1]!)[2]).toBe(tcs(before[2]!)[2])

    const col = trs(tableStructureXml(xml, { kind: 'delete-col', index: 2 })!.xml)
    for (let r = 0; r < 4; r++) expect(tcs(col[r]!)).toEqual(tcs(before[r]!).slice(0, 2))
    const head = (s: string) => s.slice(0, s.indexOf('<a:tblGrid'))
    expect(head(tableStructureXml(xml, { kind: 'insert-col', index: 0 })!.xml)).toBe(head(xml))
  })

  it('a table without merges comes out as before', async () => {
    const { table } = await merged(2, 2, [0, 0, 0, 1])
    const plain = table.anchor.originalXml.replace(/ (?:gridSpan="2"|hMerge="1")/g, '')
    const rows = trs(plain)
    const out = tableStructureXml(plain, { kind: 'insert-row', index: 0, before: true })!
    expect(trs(out.xml).slice(1)).toEqual(rows)
    expect(out.delta).toBe(table.rowHeights[0])
  })

  it('refuses an index off the table, the last row or column, and merged rows short of cells', async () => {
    const { table } = await merged(2, 2, [0, 0, 0, 1])
    const xml = table.anchor.originalXml
    expect(tableStructureXml(xml, { kind: 'insert-row', index: 2 })).toBeNull()
    expect(tableStructureXml(xml, { kind: 'delete-col', index: 2 })).toBeNull()
    const one = tableStructureXml(xml, { kind: 'delete-row', index: 0 })!.xml
    expect(tableStructureXml(one, { kind: 'delete-row', index: 0 })).toBeNull()
    const short = xml.replace(/<a:tc hMerge="1">[\s\S]*?<\/a:tc>/, '')
    expect(tableStructureXml(short, { kind: 'insert-row', index: 0 })).toBeNull()
    expect(tableStructureXml(short, { kind: 'delete-col', index: 0 })).toBeNull()
  })
})

describe.skipIf(!xmllintAvailable() && !process.env.CI)('schema', () => {
  it('a merged table validates and reopens the same after every kind of surgery', async () => {
    const { opened, table } = await merged(4, 4, [1, 1, 2, 2])
    const ops: TableStructureOp[] = [
      { kind: 'insert-row', index: 1 },
      { kind: 'insert-col', index: 1 },
      { kind: 'insert-row', index: 1, before: true },
      { kind: 'insert-col', index: 3 },
      { kind: 'delete-row', index: 2 },
      { kind: 'delete-col', index: 1 },
      { kind: 'delete-row', index: 3 },
      { kind: 'delete-col', index: 2 },
    ]
    let t = table
    for (const op of ops) {
      t = run(opened, t, op)
      const bytes = await savePptx(opened)
      expect(await validatePptx(bytes), op.kind).toEqual([])
      const again = tableOf((await openPptx(bytes)).deck.slides[0]!)
      expect(shape(again), op.kind).toEqual(shape(t))
      expect(texts(again), op.kind).toEqual(texts(t))
    }
    expect(shape(t)).toEqual(Array(4).fill('1x1 1x1 1x1 1x1'))
    expect(t.anchor.originalXml).not.toMatch(/gridSpan|rowSpan|hMerge|vMerge/)
  })
})
