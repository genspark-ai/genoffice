// @vitest-environment jsdom
import { beforeEach, describe, expect, it, vi } from 'vitest'

import type { ActionCtx } from '../src/renderer/action-context'
import { applyTextAnchor, applyTextDirection, readTextBody } from '../src/renderer/text-direction'

const call = () => vi.fn(async (_op: { cells?: unknown[] }) => ({ id: 'slide' }))
const api = {
  setTableCellVert: call(),
  setTableCellAnchor: call(),
  setTextBodyProps: call(),
  setTextAnchor: call(),
}

const shape = (id: string, vert?: string, anchor = 'top') => ({
  type: 'shape',
  sourceId: id,
  text: { anchor, ...(vert ? { vert } : {}) },
})
const cell = (row: number, col: number, vert?: string, anchor = 'top') => ({
  row,
  col,
  x: col * 10,
  y: row * 10,
  w: 10,
  h: 10,
  text: { anchor, ...(vert ? { vert } : {}) },
})
const table = {
  type: 'table',
  sourceId: 'tbl',
  cells: [cell(0, 0), cell(0, 1, 'vert'), cell(1, 0), cell(1, 1, undefined, 'bottom')],
}

// a group holding a shape and a group of one more
const group = {
  type: 'group',
  sourceId: 'grp2',
  children: [
    shape('m1'),
    { type: 'group', sourceId: 'sub', children: [shape('m2', undefined, 'middle')] },
    { type: 'picture', sourceId: 'pic' },
  ],
}

function makeCtx(over: Record<string, unknown> = {}): ActionCtx {
  const nodes = [shape('a'), shape('b', 'vert270', 'middle'), shape('kid', 'vert'), table, group]
  return {
    current: 2,
    slide: { nodes },
    selectedIds: [],
    selectedNode: null,
    editing: null,
    editingCell: null,
    tableRange: null,
    editingActiveRef: { current: false },
    findNodeCtx: (id: string) => {
      const node = nodes.find((n) => n.sourceId === id)
      return node ? { node, ...(id === 'kid' ? { groupId: 'grp' } : {}) } : null
    },
    groupIdOf: (id: string) => (id === 'kid' ? 'grp' : undefined),
    applySlide: vi.fn(),
    startEdit: vi.fn(),
    ...over,
  } as unknown as ActionCtx
}

const settle = async () => {
  for (let i = 0; i < 6; i++) await Promise.resolve()
}

describe('Text Direction and Align Text', () => {
  beforeEach(() => {
    vi.clearAllMocks()
    ;(window as unknown as { slidesApi: typeof api }).slidesApi = api
  })

  it('reads the value the selected shapes agree on, and none when they differ', () => {
    expect(readTextBody(makeCtx())).toEqual({
      has: false,
      vert: null,
      anchor: null,
      centered: null,
    })
    expect(readTextBody(makeCtx({ selectedIds: ['a'] }))).toEqual({
      has: true,
      vert: 'horz',
      anchor: 'top',
      centered: null,
    })
    expect(readTextBody(makeCtx({ selectedIds: ['a', 'b'] }))).toEqual({
      has: true,
      vert: null,
      anchor: null,
      centered: null,
    })
  })

  it('reads the picked cells of a table, or all of its cells when none is picked', () => {
    const ref = { row: 0, col: 1 }
    const picked = makeCtx({
      selectedIds: ['tbl'],
      selectedNode: table,
      tableRange: { sourceId: 'tbl', anchor: ref, focus: ref },
    })
    // a cell also says whether its text block is centred across it
    expect(readTextBody(picked)).toEqual({
      has: true,
      vert: 'vert',
      anchor: 'top',
      centered: false,
    })
    const whole = makeCtx({ selectedIds: ['tbl'], selectedNode: table })
    expect(readTextBody(whole)).toEqual({
      has: true,
      vert: null,
      anchor: null,
      centered: false,
    })
  })

  it('turns every selected text shape in one call, group members with their group, and skips those already there', async () => {
    const ctx = makeCtx({ selectedIds: ['a', 'b', 'kid'] })
    applyTextDirection(() => ctx, 'vert')
    await settle()
    expect(api.setTextBodyProps).toHaveBeenCalledTimes(1)
    expect(api.setTextBodyProps).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceId: 'a',
      targets: [{ sourceId: 'a' }, { sourceId: 'b' }],
      props: { vert: 'vert' },
    })
    expect(ctx.applySlide).toHaveBeenCalledWith(2, { id: 'slide' })

    applyTextDirection(() => makeCtx({ selectedIds: ['kid'] }), 'horz')
    await settle()
    expect(api.setTextBodyProps).toHaveBeenLastCalledWith(
      expect.objectContaining({ targets: [{ sourceId: 'kid', groupId: 'grp' }] }),
    )
  })

  it('makes no call when every target already has the direction', async () => {
    applyTextDirection(() => makeCtx({ selectedIds: ['a'] }), 'horz')
    await settle()
    expect(api.setTextBodyProps).not.toHaveBeenCalled()
  })

  it('turns the picked cells only, and all cells of a table with none picked', async () => {
    const picked = makeCtx({
      selectedIds: ['tbl'],
      selectedNode: table,
      tableRange: { sourceId: 'tbl', anchor: { row: 0, col: 0 }, focus: { row: 0, col: 1 } },
    })
    applyTextDirection(() => picked, 'vert')
    await settle()
    expect(api.setTableCellVert).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceId: 'tbl',
      cells: [{ row: 0, col: 0 }],
      vert: 'vert',
    })
    expect(api.setTextBodyProps).not.toHaveBeenCalled()

    applyTextDirection(() => makeCtx({ selectedIds: ['tbl'], selectedNode: table }), 'wordArtVert')
    await settle()
    expect(api.setTableCellVert.mock.lastCall![0].cells).toHaveLength(4)
  })

  it('Align Text reaches shapes and group members in one call, and the cells of a table', async () => {
    applyTextAnchor(() => makeCtx({ selectedIds: ['a', 'b', 'kid'] }), 'middle')
    await settle()
    expect(api.setTextAnchor).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceId: 'a',
      sourceIds: ['a'],
      members: [{ sourceId: 'kid', groupId: 'grp' }],
      anchor: 'middle',
    })

    // a selected group: its text members through the groups inside it, less those already there
    expect(readTextBody(makeCtx({ selectedIds: ['grp2'] }))).toEqual({
      has: true,
      vert: 'horz',
      anchor: null,
      centered: null,
    })
    applyTextAnchor(() => makeCtx({ selectedIds: ['grp2'] }), 'middle')
    await settle()
    expect(api.setTextAnchor).toHaveBeenLastCalledWith({
      slideIndex: 2,
      sourceId: 'm1',
      sourceIds: [],
      members: [{ sourceId: 'm1', groupId: 'grp2' }],
      anchor: 'middle',
    })
    applyTextDirection(() => makeCtx({ selectedIds: ['grp2'] }), 'vert')
    await settle()
    expect(api.setTextBodyProps).toHaveBeenLastCalledWith(
      expect.objectContaining({
        targets: [
          { sourceId: 'm1', groupId: 'grp2' },
          { sourceId: 'm2', groupId: 'grp2' },
        ],
      }),
    )

    // the shape being typed in, inside the group being edited: its text is opened again
    // after the change, which looks for it past the end of a test that never draws it
    const editor = document.createElement('div')
    editor.className = 'slide-text-editor'
    editor.tabIndex = 0
    editor.append(document.createElement('div'))
    const startEdit = vi.fn(() => {
      document.body.append(editor)
      editor.focus()
    })
    applyTextAnchor(() => makeCtx({ editing: { sourceId: 'kid' }, startEdit }), 'bottom')
    await vi.waitFor(() => expect(startEdit).toHaveBeenCalledOnce())
    await settle()
    editor.remove()
    expect(api.setTextAnchor).toHaveBeenLastCalledWith(
      expect.objectContaining({ sourceIds: [], members: [{ sourceId: 'kid', groupId: 'grp' }] }),
    )

    applyTextAnchor(() => makeCtx({ selectedIds: ['tbl'], selectedNode: table }), 'bottom')
    await settle()
    expect(api.setTableCellAnchor).toHaveBeenCalledWith(
      expect.objectContaining({ sourceId: 'tbl', anchor: 'bottom' }),
    )
    expect(api.setTableCellAnchor.mock.lastCall![0].cells).toHaveLength(4)
  })
})
