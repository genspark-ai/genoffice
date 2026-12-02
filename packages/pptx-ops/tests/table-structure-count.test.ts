/** tableStructure takes several rows or columns in one op; tableMerge takes a rectangle; setFont takes a cell list. */
import { describe, it, expect, beforeEach } from 'vitest'
import {
  createBlankPptx,
  openPptx,
  type OpenedPptx,
  type TableElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

let opened: OpenedPptx
const table = () =>
  opened.deck.slides[0]!.elements.find((el) => el.type === 'table') as TableElement

beforeEach(async () => {
  opened = await openPptx(await createBlankPptx())
  const r = runTxn(opened, {
    ops: [
      {
        op: 'addTable',
        target: { slide: 0 },
        rows: 4,
        cols: 3,
        offset: { x: 0, y: 0, cx: 2743200, cy: 1828800 },
      },
    ],
  })
  expect(r.applied).toBe(true)
})

const structure = (extra: Record<string, unknown>) =>
  runTxn(opened, {
    ops: [{ op: 'tableStructure', target: { slide: 0, el: table().id }, ...extra }],
  })

describe('tableStructure count', () => {
  it('deletes that many rows from the index on', () => {
    expect(structure({ kind: 'delete-row', index: 1, count: 2 }).applied).toBe(true)
    expect(table().rowHeights).toHaveLength(2)
  })

  it('deletes that many columns from the index on', () => {
    expect(structure({ kind: 'delete-col', index: 0, count: 2 }).applied).toBe(true)
    expect(table().colWidths).toHaveLength(1)
  })

  it('refuses to delete every row, or past the last one, and leaves the table as it was', () => {
    expect(structure({ kind: 'delete-row', index: 0, count: 4 }).applied).toBe(false)
    expect(structure({ kind: 'delete-row', index: 3, count: 2 }).applied).toBe(false)
    expect(table().rowHeights).toHaveLength(4)
  })

  it('inserts that many rows or columns beside the index', () => {
    expect(structure({ kind: 'insert-row', index: 0, count: 3 }).applied).toBe(true)
    expect(table().rowHeights).toHaveLength(7)
    expect(structure({ kind: 'insert-col', index: 2, before: true, count: 2 }).applied).toBe(true)
    expect(table().colWidths).toHaveLength(5)
  })
})

describe('setFont on picked cells', () => {
  const bolds = () =>
    table().rows.map((row) => row.map((c) => !!c.text?.paragraphs[0]?.runs[0]?.bold))

  beforeEach(() => {
    const r = runTxn(opened, {
      ops: [0, 1, 2, 3].flatMap((row) =>
        [0, 1, 2].map((col) => ({
          op: 'setTableCell',
          target: { slide: 0, el: table().id },
          row,
          col,
          paragraphs: [{ runs: [{ text: `r${row}c${col}` }] }],
        })),
      ),
    })
    expect(r.applied).toBe(true)
  })

  it('formats only the cells it names', () => {
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setFont',
          target: { slide: 0, el: table().id },
          font: { bold: true },
          cells: [
            { row: 0, col: 1 },
            { row: 2, col: 2 },
          ],
        },
      ],
    })
    expect(r.applied).toBe(true)
    expect(bolds()).toEqual([
      [false, true, false],
      [false, false, false],
      [false, false, true],
      [false, false, false],
    ])
  })

  it('formats every cell without a list', () => {
    const r = runTxn(opened, {
      ops: [{ op: 'setFont', target: { slide: 0, el: table().id }, font: { bold: true } }],
    })
    expect(r.applied).toBe(true)
    expect(bolds().flat().every(Boolean)).toBe(true)
  })
})

describe('tableStructure on a table with merged cells', () => {
  const spans = () =>
    table().rows.map((row) =>
      row.map((c) => (c.merged ? 'x' : `${c.gridSpan ?? 1}x${c.rowSpan ?? 1}`)).join(' '),
    )
  beforeEach(() => {
    const r = runTxn(opened, {
      ops: [
        {
          op: 'tableMerge',
          target: { slide: 0, el: table().id },
          kind: 'merge-range',
          row: 1,
          col: 0,
          row2: 2,
          col2: 1,
        },
      ],
    })
    expect(r.applied).toBe(true)
  })

  it('several rows inserted inside the merge all join it; several at its edge do not', () => {
    expect(structure({ kind: 'insert-row', index: 1, count: 2 }).applied).toBe(true)
    expect(spans()).toEqual([
      '1x1 1x1 1x1',
      '2x4 x 1x1',
      'x x 1x1',
      'x x 1x1',
      'x x 1x1',
      '1x1 1x1 1x1',
    ])
    expect(structure({ kind: 'insert-col', index: 1, count: 2 }).applied).toBe(true)
    expect(spans()[1]).toBe('2x4 x 1x1 1x1 1x1')
    expect(spans()[0]).toBe('1x1 1x1 1x1 1x1 1x1')
  })

  it('several rows or columns deleted through the merge leave what is left of it', () => {
    expect(structure({ kind: 'delete-row', index: 0, count: 2 }).applied).toBe(true)
    expect(spans()).toEqual(['2x1 x 1x1', '1x1 1x1 1x1'])
    expect(structure({ kind: 'delete-col', index: 0, count: 2 }).applied).toBe(true)
    expect(spans()).toEqual(['1x1', '1x1'])
    expect(table().anchor.originalXml).not.toMatch(/gridSpan|rowSpan|hMerge|vMerge/)
  })
})

describe('tableMerge merge-range', () => {
  it('merges the rectangle and needs its far corner', () => {
    const merge = (extra: Record<string, unknown>) =>
      runTxn(opened, {
        ops: [
          {
            op: 'tableMerge',
            target: { slide: 0, el: table().id },
            kind: 'merge-range',
            row: 0,
            col: 0,
            ...extra,
          },
        ],
      })
    expect(merge({}).applied).toBe(false)
    expect(merge({ row2: 1, col2: 2 }).applied).toBe(true)
    expect(table().rows[0]![0]).toMatchObject({ gridSpan: 3, rowSpan: 2 })
  })
})
