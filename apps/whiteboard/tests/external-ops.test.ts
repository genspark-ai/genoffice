import { describe, expect, it } from 'vitest'
import { isExpired, runExternalOps } from '../src/renderer/external-ops'
import { externalOpsResult } from '../src/shared/external-ops'
import { blankBoard, type Board, type Shape } from '../src/shared/board'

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
const board = (...shapes: Shape[]): Board => ({ ...blankBoard('Plan'), shapes })
let next = 0
const id = () => `n${next++}`

describe('operations from outside the editor', () => {
  it('returns the changed board, what applied and the objects still there to select', () => {
    const before = board(note('a'), note('b'))
    const out = runExternalOps(
      before,
      [
        { op: 'move', id: 'a', x: 40, y: 50 },
        { op: 'delete', id: 'b' },
      ],
      true,
      id,
    )
    expect(out.board!.shapes).toEqual([note('a', { x: 40, y: 50 })])
    expect(out.applied.map((a) => a.op)).toEqual(['move', 'delete'])
    expect(out.touched).toEqual(['a'])
    expect(before.shapes).toHaveLength(2)
  })

  it('atomic: one rejected operation leaves the board alone and reports nothing applied', () => {
    const ops = [
      { op: 'update', id: 'a', text: 'new' },
      { op: 'move', id: 'gone', x: 1, y: 1 },
    ]
    const before = board(note('a'))
    const atomic = runExternalOps(before, ops, true, id)
    expect(atomic.board).toBeUndefined()
    expect(atomic.applied).toEqual([])
    expect(atomic.rejected).toEqual([{ index: 1, op: 'move', reason: 'missing' }])

    const each = runExternalOps(before, ops, false, id)
    expect(each.board!.shapes[0]).toMatchObject({ text: 'new' })
    expect(each.applied).toHaveLength(1)
    expect(each.rejected).toHaveLength(1)
  })

  it('a list that changes nothing has no board to commit', () => {
    const before = board(note('a', { locked: true }))
    const out = runExternalOps(before, [{ op: 'move', id: 'a', dx: 5, dy: 5 }], false, id)
    expect(out.board).toBeUndefined()
    expect(out.rejected[0]!.reason).toBe('locked')
  })

  it('the answer sent back to the main process passes its check', () => {
    const {
      board: _board,
      touched: _touched,
      ...result
    } = runExternalOps(board(note('a')), [{ op: 'lock', id: 'a' }, { op: 'nope' }], false, id)
    expect(externalOpsResult.safeParse(result).success).toBe(true)
  })

  it('a request past its deadline is not applied, so a caller told it failed can resend it', () => {
    expect(isExpired({ expires: 1000 }, 999)).toBe(false)
    expect(isExpired({ expires: 1000 }, 1000)).toBe(false)
    expect(isExpired({ expires: 1000 }, 1001)).toBe(true)
    expect(isExpired({ expires: undefined as unknown as number }, 1)).toBe(true)
  })
})
