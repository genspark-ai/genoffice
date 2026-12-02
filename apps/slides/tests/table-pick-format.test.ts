// @vitest-environment jsdom
import { beforeEach, describe, expect, it, vi } from 'vitest'
import type { ActionCtx } from '../src/renderer/action-context'
import { onFontSize, onTextToggle } from '../src/renderer/style-actions'
import { insertAtTarget } from '../src/renderer/table-actions'

const run = (text: string, bold = false) => ({ text, bold })
const cell = (row: number, col: number, bold = false) => ({
  row,
  col,
  text: { lines: [{ runs: [run(`r${row}c${col}`, bold)] }] },
})

const api = {
  setElementFont: vi.fn(async (_op: unknown) => ({ nodes: [] })),
  tableStructure: vi.fn(async (_op: unknown) => ({ slide: { nodes: [] }, sourceId: 'tbl2' })),
}

function makeCtx(over: Record<string, unknown> = {}): ActionCtx {
  const node = {
    type: 'table',
    sourceId: 'tbl',
    cells: [cell(0, 0, true), cell(0, 1, true), cell(1, 0), cell(1, 1)],
  }
  return {
    current: 0,
    editing: null,
    editingCell: null,
    selectedIds: ['tbl'],
    selectedNode: node,
    slide: { nodes: [node] },
    tableRange: null,
    groupIdOf: () => undefined,
    findNodeCtx: () => ({ node }),
    applySlide: vi.fn(),
    setSelectedIds: vi.fn(),
    setEditingCell: vi.fn(),
    setTableRange: vi.fn(),
    setStatus: vi.fn(),
    ...over,
  } as unknown as ActionCtx
}

const pick = (r1: number, c1: number, r2 = r1, c2 = c1) => ({
  sourceId: 'tbl',
  anchor: { row: r1, col: c1 },
  focus: { row: r2, col: c2 },
})

beforeEach(() => {
  vi.clearAllMocks()
  ;(window as unknown as { slidesApi: typeof api }).slidesApi = api
})

describe('font formatting with cells picked in a table', () => {
  it('goes to the picked cells only', () => {
    onFontSize(makeCtx({ tableRange: pick(1, 0, 1, 1) }), 24)
    expect(api.setElementFont).toHaveBeenCalledWith(
      expect.objectContaining({
        fontSizePt: 24,
        cells: [
          { row: 1, col: 0 },
          { row: 1, col: 1 },
        ],
      }),
    )
  })

  it('goes to the whole table when no cell is picked', () => {
    onFontSize(makeCtx(), 24)
    expect(api.setElementFont.mock.calls[0]![0]).not.toHaveProperty('cells')
  })

  it('Bold turns off when every picked cell is bold, whatever the other cells are', () => {
    onTextToggle(makeCtx({ tableRange: pick(0, 0, 0, 1) }), 'bold')
    expect(api.setElementFont).toHaveBeenLastCalledWith(expect.objectContaining({ bold: false }))
    onTextToggle(makeCtx({ tableRange: pick(0, 0, 1, 0) }), 'bold')
    expect(api.setElementFont).toHaveBeenLastCalledWith(expect.objectContaining({ bold: true }))
  })
})

describe('Insert with several rows or columns picked', () => {
  it('inserts as many rows as the pick spans', async () => {
    await insertAtTarget(makeCtx({ tableRange: pick(0, 0, 1, 0) }), 'below')
    expect(api.tableStructure).toHaveBeenCalledWith(
      expect.objectContaining({ kind: 'insert-row', index: 1, count: 2 }),
    )
  })

  it('inserts as many columns as the pick spans, on the left', async () => {
    await insertAtTarget(makeCtx({ tableRange: pick(0, 0, 0, 1) }), 'left')
    expect(api.tableStructure).toHaveBeenCalledWith(
      expect.objectContaining({ kind: 'insert-col', index: 0, before: true, count: 2 }),
    )
  })
})
