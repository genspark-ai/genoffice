import { describe, expect, it } from 'vitest'
import { isExpired, runExternalOps } from '../src/renderer/external-ops'
import { externalOpsResult } from '../src/shared/external-ops'
import type { Board, Shape } from '../src/shared/board'
import { onePage, pageWith } from './one-page'

const note = (id: string, extra: Partial<Shape> = {}): Shape =>
  ({
    id,
    type: 'note',
    x: 0,
    y: 0,
    width: 100,
    height: 80,
    color: '#fef08a',
    text: id,
    ...extra,
  }) as Shape
const board = (...shapes: Shape[]): Board => onePage(shapes)
let next = 0
const id = () => `n${next++}`

describe('operations from outside the editor', () => {
  it('returns the changed board, what applied and the objects still there to select', () => {
    const before = board(note('a'), note('b'))
    const out = runExternalOps(
      before,
      'page',
      [
        { op: 'move', id: 'a', x: 40, y: 50 },
        { op: 'delete', id: 'b' },
      ],
      true,
      id,
    )
    expect(out.board!.pages[0].shapes).toEqual([note('a', { x: 40, y: 50 })])
    expect(out.page).toBe('page')
    expect(out.applied.map((a) => a.op)).toEqual(['move', 'delete'])
    expect(out.touched).toEqual(['a'])
    expect(before.pages[0].shapes).toHaveLength(2)
  })

  it('atomic: one rejected operation leaves the board alone and reports nothing applied', () => {
    const ops = [
      { op: 'update', id: 'a', text: 'new' },
      { op: 'move', id: 'gone', x: 1, y: 1 },
    ]
    const before = board(note('a'))
    const atomic = runExternalOps(before, 'page', ops, true, id)
    expect(atomic.board).toBeUndefined()
    expect(atomic.applied).toEqual([])
    expect(atomic.rejected).toEqual([{ index: 1, op: 'move', reason: 'missing' }])

    const each = runExternalOps(before, 'page', ops, false, id)
    expect(each.board!.pages[0].shapes[0]).toMatchObject({ text: 'new' })
    expect(each.applied).toHaveLength(1)
    expect(each.rejected).toHaveLength(1)
  })

  it('a list that changes nothing has no board to commit', () => {
    const before = board(note('a', { locked: true }))
    const out = runExternalOps(before, 'page', [{ op: 'move', id: 'a', dx: 5, dy: 5 }], false, id)
    expect(out.board).toBeUndefined()
    expect(out.rejected[0]!.reason).toBe('locked')
  })

  it('the answer sent back to the main process passes its check', () => {
    const {
      board: _board,
      page: _page,
      touched: _touched,
      ...result
    } = runExternalOps(
      board(note('a')),
      'page',
      [{ op: 'lock', id: 'a' }, { op: 'add_page', name: 'More' }, { op: 'nope' }],
      false,
      id,
    )
    expect(externalOpsResult.safeParse(result).success).toBe(true)
  })

  it('starts on the page it is given and ends on the page the list moved to', () => {
    const two: Board = {
      ...board(note('a')),
      pages: [pageWith([note('a')], 'p1'), pageWith([note('b')], 'p2')],
    }
    const out = runExternalOps(
      two,
      'p2',
      [
        { op: 'update', id: 'b', text: 'changed' },
        { op: 'add_page', name: 'New' },
        { op: 'add', shape: 'note', x: 0, y: 0, text: 'on the new page' },
      ],
      true,
      id,
    )
    expect(out.board!.pages.map((page) => page.name)).toEqual([undefined, undefined, 'New'])
    expect(out.board!.pages[1].shapes[0]).toMatchObject({ text: 'changed' })
    expect(out.page).toBe(out.board!.pages[2].id)
    // only what is on the page left on screen is there to select
    expect(out.touched).toEqual([out.board!.pages[2].shapes[0].id])
  })

  it('a list that only turns to another page lands without a board to commit', () => {
    const two: Board = { ...board(), pages: [pageWith([], 'p1'), pageWith([], 'p2')] }
    const out = runExternalOps(two, 'p1', [{ op: 'use_page', page: 2 }], true, id)
    expect(out.board).toBeUndefined()
    expect(out.page).toBe('p2')
    expect(out.applied).toEqual([{ index: 0, op: 'use_page', ids: [] }])
  })

  it('a request past its deadline is not applied, so a caller told it failed can resend it', () => {
    expect(isExpired({ expires: 1000 }, 999)).toBe(false)
    expect(isExpired({ expires: 1000 }, 1000)).toBe(false)
    expect(isExpired({ expires: 1000 }, 1001)).toBe(true)
    expect(isExpired({ expires: undefined as unknown as number }, 1)).toBe(true)
  })
})
