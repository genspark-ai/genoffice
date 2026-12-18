import { Schema } from '@tiptap/pm/model'
import type { EditorView } from '@tiptap/pm/view'
import { expect, it } from 'vitest'
import {
  layoutTableTracks,
  projectedTableAnchors,
  retainTableTracks,
} from '../src/renderer/pagination-table-tracks'
import type { BlockBox, TableLineSample } from '../src/renderer/pagination-types'

const schema = new Schema({
  nodes: {
    doc: { content: 'table' },
    text: {},
    table: { content: 'row+' },
    row: { content: 'cell+' },
    cell: { content: 'text*' },
  },
})

function tableMetrics(rowHtml = '<tr><td>A</td></tr><tr><td>B</td></tr><tr><td>C</td></tr>') {
  const table = document.createElement('table')
  table.innerHTML = rowHtml
  const sample: TableLineSample = {
    textHeight: 66,
    lead: 1,
    rows: Array.from({ length: 3 }, (_, i) => ({
      height: 22,
      outsideRowPx: 2,
      contentBottom: 18,
      cutYs: [8],
      ...(i === 0 && { isHeader: true }),
    })),
  }
  const block: BlockBox = {
    top: 100,
    sourcePos: 25,
    domHeight: 66,
    height: 72,
    tableLines: sample,
  }
  retainTableTracks(
    block,
    {} as EditorView,
    table,
    sample.rows.map(() => ({ borderHeight: 20, cuts: [8, 20.5] })),
  )
  const node = schema.node(
    'table',
    null,
    Array.from(table.rows, (r) =>
      schema.node(
        'row',
        null,
        Array.from(r.cells, () => schema.node('cell')),
      ),
    ),
  )
  return { block, sample, node }
}

it('sizes page fragments from natural tracks and restores them when a fill is removed', () => {
  const { block, node, sample } = tableMetrics()
  const fill = [{ row: 0, targetPx: 32, extraPx: 10, outsideRowPx: 2 }]
  const first = layoutTableTracks(block, fill, node, true)!
  expect(layoutTableTracks({ ...block, sourcePos: 30 }, [...fill], node, true)?.lines).toBe(
    first.lines,
  )
  expect(first.domHeight).toBe(76)
  expect(first.lines.rows[0]).toMatchObject({
    height: 32,
    cutYs: [8, 20.5],
    splitExtra: 10,
    isHeader: true,
    contentBottom: 18,
    outsideRowPx: 2,
  })
  expect(first.lines.rows[2]).toEqual(sample.rows[2])
  expect(sample.rows[0].height).toBe(22)
  const next = layoutTableTracks(
    { ...block, domHeight: first.domHeight, tableLines: first.lines },
    [{ row: 1, targetPx: 29, outsideRowPx: 2 }],
    node,
  )!
  expect(next.domHeight).toBe(73)
  expect(next.lines.rows[0]).toEqual(sample.rows[0])
  expect(next.lines.rows[1]).toMatchObject({ height: 29, cutYs: [8, 20.5] })
  expect(layoutTableTracks({ ...block, tableLines: next.lines }, [], node)?.lines).toEqual(sample)
})

it('requires native metrics only for tracks touched by a vertically coupled cell', () => {
  const { block, node } = tableMetrics(
    '<tr><td rowspan="2">A</td><td>B</td></tr><tr><td>C</td></tr><tr><td>D</td></tr>',
  )
  expect(
    layoutTableTracks(block, [{ row: 1, targetPx: 30, outsideRowPx: 2 }], node),
  ).toBeUndefined()
  expect(
    layoutTableTracks(block, [{ row: 2, targetPx: 30, outsideRowPx: 2 }], node)?.domHeight,
  ).toBe(74)
})

it('rebuilds a shared visual ink line when its rows move independently', () => {
  const bands = [
    { row: 0, top: 12, bottom: 24, mapped: false, text: false },
    { row: 1, top: 16, bottom: 26, mapped: true, text: true },
  ]
  expect(projectedTableAnchors(bands, [0, 0])).toEqual([{ offset: 12, mapped: true }])
  expect(projectedTableAnchors(bands, [0, 10])).toEqual([
    { offset: 12, mapped: false },
    { offset: 26, mapped: true },
  ])
})
