import { describe, expect, it } from 'vitest'
import { applyReply } from '../src/renderer/ai/apply-reply'
import { parseBoardReply } from '../src/renderer/ai/board-assistant'
import { blankBoard, type Board, type Shape } from '../src/shared/board'

const note = (id: string, x: number, extra: object = {}): Shape => ({
  id,
  type: 'note',
  x,
  y: 0,
  width: 100,
  height: 80,
  color: '#fef08a',
  text: id,
  ...extra,
})
const board: Board = {
  ...blankBoard('B'),
  shapes: [note('a', 0), note('b', 300, { locked: true })],
}
const ids = () => {
  let n = 0
  return () => `n${++n}`
}
const origin = (shapes: readonly Shape[]) => ({ x: shapes.length * 1000, y: 0 })
const reply = (value: object) => parseBoardReply(JSON.stringify({ answer: 'ok', ...value }))

describe('applying an assistant reply', () => {
  it('applies operations through the short ids of the request and reports what was refused', () => {
    const alias = new Map([
      ['o1', 'a'],
      ['o2', 'b'],
    ])
    const outcome = applyReply(
      board,
      reply({
        ops: [
          { op: 'move', id: 'o1', dx: 40 },
          { op: 'move', id: 'o2', dx: 40 },
          { op: 'delete', id: 'o9' },
          'nonsense',
        ],
      }),
      origin,
      ids(),
      alias,
    )!
    expect(outcome.board.shapes.map((shape) => shape.x)).toEqual([40, 300])
    expect(outcome.touched).toEqual(['a'])
    expect(outcome.generated).toEqual([])
    expect(outcome.rejected.map((item) => item.reason)).toEqual(['locked', 'missing', 'invalid'])
  })

  it('does not turn the answer into a text object when the reply carries operations', () => {
    const outcome = applyReply(board, reply({ ops: [{ op: 'delete', id: 'a' }] }), origin, ids())!
    expect(outcome.board.shapes.map((shape) => shape.id)).toEqual(['b'])
    expect(outcome.touched).toEqual([])
  })

  it('returns the same board when every operation is refused', () => {
    const outcome = applyReply(board, reply({ ops: [{ op: 'delete', id: 'b' }] }), origin, ids())!
    expect(outcome.board).toBe(board)
    expect(outcome.rejected).toHaveLength(1)
  })

  it('places generated notes after the operations, measured on their result', () => {
    const outcome = applyReply(
      board,
      reply({
        ops: [{ op: 'delete', id: 'a' }],
        groups: [{ title: 'New', notes: ['One'] }],
      }),
      origin,
      ids(),
    )!
    expect(outcome.generated.map((shape) => shape.type)).toEqual(['frame', 'note'])
    expect(outcome.generated[0].x).toBe(1000)
    expect(outcome.board.shapes).toHaveLength(3)
    expect(outcome.touched).toEqual(outcome.generated.map((shape) => shape.id))
  })

  it('still inserts a plain answer as text, and gives up when nothing fits', () => {
    const plain = applyReply(board, reply({}), origin, ids())!
    expect(plain.generated.map((shape) => shape.type)).toEqual(['text'])
    const full: Board = {
      ...board,
      shapes: Array.from({ length: 5000 }, (_, i) => note(`s${i}`, i)),
    }
    expect(applyReply(full, reply({}), origin, ids())).toBeUndefined()
  })

  it('accepts a reply that is only operations and drops a malformed ops field', () => {
    expect(reply({ answer: '', ops: [{ op: 'lock', id: 'a' }] }).ops).toHaveLength(1)
    expect(reply({ ops: 'move everything' }).ops).toBeUndefined()
  })
})
