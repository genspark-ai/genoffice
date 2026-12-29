import { describe, expect, it } from 'vitest'
import { MAX_OPS, applyBoardOps } from '../src/ops'
import { boardSchema, type Board, type Shape } from '../src/shared/board'
import { pageWith } from './one-page'

const note = (id: string, text = id): Shape =>
  ({ id, type: 'note', x: 0, y: 0, width: 100, height: 80, color: '#fef08a', text }) as Shape
const board = (): Board => ({
  format: 'genoffice-whiteboard',
  version: 2,
  title: 'Plan',
  pages: [pageWith([note('a')], 'p1'), { ...pageWith([note('b')], 'p2'), name: 'Details' }],
})
const ids = () => {
  let next = 0
  return () => `n${next++}`
}
const run = (ops: unknown[], start?: string, from = board()) =>
  applyBoardOps(from, start, ops, { id: ids() })

describe('operations over a board with pages', () => {
  it('changes the page it starts on and leaves the others as they were', () => {
    const from = board()
    const out = run([{ op: 'update', id: 'b', text: 'new' }], 'p2', from)
    expect(out.board.pages[0]).toBe(from.pages[0])
    expect(out.board.pages[1].shapes[0]).toMatchObject({ text: 'new' })
    expect(out.page).toBe('p2')
    expect(run([{ op: 'update', id: 'b', text: 'new' }], 'p1').rejected).toEqual([
      { index: 0, op: 'update', reason: 'missing' },
    ])
  })

  it('starts on the first page when no page, or one that is gone, is named', () => {
    expect(run([{ op: 'delete', id: 'a' }]).board.pages[0].shapes).toEqual([])
    expect(run([{ op: 'delete', id: 'a' }], 'gone').page).toBe('p1')
  })

  it('adds a page after the current one, and what follows lands on it', () => {
    const out = run([
      { op: 'add_page', name: ' Flow ' },
      { op: 'add', shape: 'note', x: 10, y: 20, text: 'one', id: 'first' },
      { op: 'rename_page', name: 'Flow 2' },
      { op: 'add', shape: 'note', x: 300, y: 20, text: 'two', id: 'second' },
      { op: 'connect', from: 'first', to: 'second' },
    ])
    expect(out.rejected).toEqual([])
    expect(out.applied.map((item) => [item.index, item.op])).toEqual([
      [0, 'add_page'],
      [1, 'add'],
      [2, 'rename_page'],
      [3, 'add'],
      [4, 'connect'],
    ])
    expect(out.board.pages.map((page) => page.name)).toEqual([undefined, 'Flow 2', 'Details'])
    expect(out.board.pages[1].shapes.map((shape) => shape.type)).toEqual(['note', 'note', 'arrow'])
    expect(out.page).toBe(out.board.pages[1].id)
    expect(boardSchema.safeParse(out.board).success).toBe(true)
  })

  it('turns to a page by its number, and refuses one the board does not have', () => {
    const out = run([
      { op: 'use_page', page: 2 },
      { op: 'delete', id: 'b' },
      { op: 'use_page', page: 3 },
      { op: 'use_page', page: 0 },
    ])
    expect(out.board.pages[1].shapes).toEqual([])
    expect(out.page).toBe('p2')
    expect(out.rejected).toEqual([
      { index: 2, op: 'use_page', reason: 'missing' },
      { index: 3, op: 'use_page', reason: 'invalid' },
    ])
  })

  it('deletes the current page and moves to the one after it, or the last', () => {
    const first = run([{ op: 'delete_page' }])
    expect(first.board.pages.map((page) => page.id)).toEqual(['p2'])
    expect(first.page).toBe('p2')
    const last = run([{ op: 'delete_page' }], 'p2')
    expect(last.page).toBe('p1')
    // a board keeps one page
    expect(run([{ op: 'delete_page' }, { op: 'delete_page' }]).rejected).toEqual([
      { index: 1, op: 'delete_page', reason: 'unsupported' },
    ])
  })

  it('refuses a page past the most a board holds, and an entry past the most a list holds', () => {
    const full: Board = {
      ...board(),
      pages: Array.from({ length: 200 }, (_, at) => pageWith([], `p${at}`)),
    }
    expect(run([{ op: 'add_page' }], undefined, full).rejected[0]).toMatchObject({
      reason: 'limit',
    })
    const many = Array.from({ length: MAX_OPS + 1 }, () => ({ op: 'rename_page', name: 'x' }))
    const out = run(many)
    expect(out.rejected.at(-1)).toEqual({ index: MAX_OPS, op: 'rename_page', reason: 'limit' })
  })

  it('reports a page operation whose fields do not fit', () => {
    expect(run([{ op: 'rename_page' }, { op: 'rename_page', name: '  ' }]).rejected).toEqual([
      { index: 0, op: 'rename_page', reason: 'invalid' },
      { index: 1, op: 'rename_page', reason: 'invalid' },
    ])
  })
})
