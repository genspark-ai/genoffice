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
    expect(JSON.parse(selected).board.objects).toEqual([{ type: 'note', text: 'Shipping ideas' }])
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
        groups: [{ title: 'Ideas', notes: ['Start small', '好主意'.repeat(90)] }],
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
})
