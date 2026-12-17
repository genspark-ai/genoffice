import { describe, expect, it } from 'vitest'
import { blankBoard, boardSchema, type Board } from '../src/shared/board'
import {
  buildBoardPrompt,
  makeReplyShapes,
  parseBoardReply,
} from '../src/renderer/ai/board-assistant'

const note = { x: 10, y: 10, width: 160, height: 120, color: '#ffffff', type: 'note' as const }
const board: Board = {
  ...blankBoard('Workshop'),
  shapes: [
    { ...note, id: 'selected', text: 'Shipping ideas' },
    { ...note, id: 'other', text: 'Private notes outside selection' },
  ],
}

describe('whiteboard assistant', () => {
  it('includes only explicitly scoped board text in the request', () => {
    const selection = new Set(['selected'])
    const selected = buildBoardPrompt(board, selection, 'selection', 'Summarize', [])
    expect(JSON.parse(selected).board.objects).toEqual([
      {
        id: 'o1',
        type: 'note',
        x: 10,
        y: 10,
        width: 160,
        height: 120,
        color: '#ffffff',
        text: 'Shipping ideas',
      },
    ])
    expect(buildBoardPrompt(board, selection, 'board', 'Summarize', [])).toContain('Private notes')
    expect(
      JSON.parse(buildBoardPrompt(board, selection, 'none', 'Summarize', [])),
    ).not.toHaveProperty('board')
  })

  it('rejects oversized or invalid structured replies and accepts a plain response', () => {
    expect(() => parseBoardReply('{"groups":[')).toThrow()
    expect(() =>
      parseBoardReply(
        JSON.stringify({
          answer: '',
          groups: [{ title: 'Ideas', notes: ['x'.repeat(321)] }],
        }),
      ),
    ).toThrow()
    expect(parseBoardReply('Try a smaller workshop.')).toEqual({
      answer: 'Try a smaller workshop.',
      groups: [],
    })
  })

  it('turns a reply into editable frames and sticky notes with unique IDs', () => {
    const reply = parseBoardReply(
      JSON.stringify({
        answer: 'Two ideas',
        groups: [{ title: 'Ideas', notes: ['Start small', '\u597d\u4e3b\u610f'.repeat(90)] }],
      }),
    )
    let id = 0
    const shapes = makeReplyShapes(reply, { x: -20, y: 4 }, () => `new-${++id}`)
    expect(shapes.map((shape) => shape.type)).toEqual(['frame', 'note', 'note'])
    expect(shapes[0].height).toBeGreaterThan(shapes[2].height)
    expect(
      boardSchema.parse({ ...board, shapes: [...board.shapes, ...shapes] }).shapes,
    ).toHaveLength(5)
    expect(board.shapes).toHaveLength(2)
  })

  it('drops a connector end that points at an object cut from an oversized request', () => {
    const filler = Array.from({ length: 60 }, (_, index) => ({
      ...note,
      id: `filler${index}`,
      text: '\u0001'.repeat(1000),
    }))
    const big = {
      ...blankBoard('Big'),
      shapes: [
        { ...note, id: 'first', text: 'First' },
        {
          id: 'link',
          type: 'arrow' as const,
          x: 0,
          y: 0,
          width: 1,
          height: 1,
          color: '#253247',
          points: [
            { x: 0, y: 0 },
            { x: 1, y: 1 },
          ],
          from: 'first',
          to: 'last',
        },
        ...filler,
        { ...note, id: 'last', text: 'Last' },
      ],
    } as Board
    const objects = JSON.parse(buildBoardPrompt(big, new Set(), 'board', 'Tidy', [])).board
      .objects as { id: string; from?: string; to?: string }[]
    const sent = new Set(objects.map((object) => object.id))
    expect(objects.length).toBeLessThan(big.shapes.length)
    const arrow = objects.find((object) => object.from)!
    expect(sent.has(arrow.from!)).toBe(true)
    expect(arrow.to).toBeUndefined()
  })
})
