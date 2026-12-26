import { describe, expect, it } from 'vitest'
import {
  buildBoardPrompt,
  makeReplyShapes,
  parseBoardReply,
  type Titled,
} from '../src/renderer/ai/board-assistant'
import { pageShapes } from './one-page'

const note = { x: 10, y: 10, width: 160, height: 120, color: '#ffffff', type: 'note' as const }
const board: Titled = {
  title: 'Workshop',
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
    expect(pageShapes([...board.shapes, ...shapes])).toHaveLength(5)
    expect(board.shapes).toHaveLength(2)
  })

  it('drops a connector end that points at an object cut from an oversized request', () => {
    const filler = Array.from({ length: 60 }, (_, index) => ({
      ...note,
      id: `filler${index}`,
      text: '\u0001'.repeat(1000),
    }))
    const big = {
      title: 'Big',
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
    } as Titled
    const objects = JSON.parse(buildBoardPrompt(big, new Set(), 'board', 'Tidy', [])).board
      .objects as { id: string; from?: string; to?: string }[]
    const sent = new Set(objects.map((object) => object.id))
    expect(objects.length).toBeLessThan(big.shapes.length)
    const arrow = objects.find((object) => object.from)!
    expect(sent.has(arrow.from!)).toBe(true)
    expect(arrow.to).toBeUndefined()
  })

  it('says which page the objects are on, where the board has more than one', () => {
    const one = JSON.parse(buildBoardPrompt(board, new Set(), 'board', 'Summarize', []))
    expect(one.board).not.toHaveProperty('page')
    const page = { number: 2, of: 3, name: 'Risks' }
    const paged = JSON.parse(buildBoardPrompt({ ...board, page }, new Set(), 'board', 'Sum', []))
    expect(paged.board.page).toEqual(page)
  })

  it('reads a reply meant for a new page, and keeps the reply when that part is malformed', () => {
    const reply = { answer: 'Done', groups: [{ title: 'Ideas', notes: ['One'] }] }
    expect(
      parseBoardReply(JSON.stringify({ ...reply, newPage: { name: ' Risks ' } })).newPage,
    ).toEqual({ name: 'Risks' })
    expect(parseBoardReply(JSON.stringify({ ...reply, newPage: {} })).newPage).toEqual({})
    expect(parseBoardReply(JSON.stringify(reply)).newPage).toBeUndefined()
    const bad = parseBoardReply(JSON.stringify({ ...reply, newPage: 'yes' }))
    expect(bad.newPage).toBeUndefined()
    expect(bad.groups).toHaveLength(1)
  })
})
