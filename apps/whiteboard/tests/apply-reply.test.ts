import { describe, expect, it } from 'vitest'
import { applyReply } from '../src/renderer/ai/apply-reply'
import { parseBoardReply } from '../src/renderer/ai/board-assistant'
import { blankBoard, type Board, type Shape } from '../src/shared/board'
import { swimlaneShapes } from '../src/renderer/swimlanes'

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

  it('counts as changed what a move carries along, and nothing else', () => {
    let n = 0
    const pool = swimlaneShapes(
      { title: 'Team', lanes: ['One', 'Two'], orientation: 'horizontal', origin: { x: 0, y: 0 } },
      () => `p${++n}`,
    )
    const lane = pool.find((shape) => shape.type === 'lane')!
    const rider = { ...note('rider', lane.x + 80), y: lane.y + 10, width: 40, height: 20 }
    const pooled: Board = { ...board, shapes: [...pool, rider, note('far', 5000)] }
    const outcome = applyReply(
      pooled,
      reply({ ops: [{ op: 'move', id: lane.id, dx: 100, dy: 50 }] }),
      origin,
      ids(),
    )!
    expect(outcome.touched).toEqual([lane.id])
    expect(outcome.changed.map((shape) => shape.id).sort()).toEqual(
      [...pool.map((shape) => shape.id), 'rider'].sort(),
    )
  })

  it('counts a reordered object as changed', () => {
    const outcome = applyReply(
      { ...board, shapes: [note('a', 0), note('c', 600)] },
      reply({ ops: [{ op: 'order', id: 'a', to: 'front' }] }),
      origin,
      ids(),
    )!
    expect(outcome.changed.map((shape) => shape.id)).toEqual(['a'])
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

  it('places a generated picture on the board, scaled down, and nothing for one not generated', () => {
    const reply = parseBoardReply(
      '{"answer":"A house.","groups":[],"picture":{"prompt":"a small house","aspect":"4:3"}}',
    )
    expect(reply.picture).toEqual({ prompt: 'a small house', aspect: '4:3' })
    const src = 'data:image/png;base64,AAAA'
    const outcome = applyReply(
      board,
      { ...reply, image: { src, width: 1600, height: 1200 } },
      origin,
      ids(),
    )
    expect(outcome?.generated).toEqual([
      { id: 'n1', type: 'image', color: '#ffffff', x: 2000, y: 0, src, width: 480, height: 360 },
    ])
    expect(outcome?.board.shapes).toHaveLength(3)
  })

  it('drops a picture request it cannot read and keeps the rest of the reply', () => {
    const reply = parseBoardReply('{"answer":"Done.","groups":[],"picture":{"aspect":"4:3"}}')
    expect(reply.picture).toBeUndefined()
    expect(reply.answer).toBe('Done.')
  })
})
