import { describe, expect, it } from 'vitest'
import {
  buildBoardPrompt,
  buildBoardRequest,
  makeReplyShapes,
  parseBoardReply,
  type Titled,
} from '../src/renderer/ai/board-assistant'
import { sentSize } from '../src/renderer/ai/board-picture'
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
  it('sends what is selected, and the page where nothing is', () => {
    const selection = new Set(['selected'])
    const selected = buildBoardPrompt(board, selection, 'Summarize', [])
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
    expect(buildBoardPrompt(board, new Set(), 'Summarize', [])).toContain('Private notes')
  })

  it('pictures the objects the request lists, and no others', () => {
    const jumps = { style: 'arc' as const }
    const whole = buildBoardRequest({ ...board, lineJumps: jumps }, new Set(), 'Tidy', [])
    expect(whole.pictured).toEqual({ shapes: board.shapes, lineJumps: jumps })
    const part = buildBoardRequest(board, new Set(['selected']), 'Tidy', [])
    expect(part.pictured?.shapes.map((shape) => shape.id)).toEqual(['selected'])
    expect(
      buildBoardRequest({ title: 'Empty', shapes: [] }, new Set(), 'Hi', []),
    ).not.toHaveProperty('pictured')
    // objects cut from an oversized request are not in its picture either
    const many = Array.from({ length: 260 }, (_, at) => ({ ...note, id: `n${at}`, text: 'x' }))
    const cut = buildBoardRequest({ title: 'Many', shapes: many }, new Set(), 'Tidy', [])
    expect(cut.pictured?.shapes.length).toBe(cut.ids.size)
    expect(cut.ids.size).toBeLessThan(many.length)
  })

  it('lists the objects on screen first where a page has more than the list holds', () => {
    const many = Array.from({ length: 260 }, (_, at) => ({
      ...note,
      id: `n${at}`,
      x: at * 300,
      y: 0,
      text: `note ${at}`,
    }))
    const page = { title: 'Many', shapes: many }
    const read = (view?: { x: number; y: number; width: number; height: number }) => {
      const request = buildBoardRequest(page, new Set(), 'Tidy', [], view)
      const { objects, omitted } = JSON.parse(request.user).board as {
        objects: { id: string; text: string }[]
        omitted?: number
      }
      return { request, objects, omitted }
    }
    // without a view, the first objects of the page, as before
    const start = read()
    expect(start.objects).toHaveLength(200)
    expect(start.omitted).toBe(60)
    expect(start.objects.at(-1)!.text).toBe('note 199')
    // looking at the far end of the page, the objects there are the ones listed, in page order
    const end = read({ x: 259 * 300 - 900, y: -100, width: 1200, height: 600 })
    expect(end.omitted).toBe(60)
    expect(end.objects.map((object) => object.text)).toEqual(
      many.slice(60).map((shape) => shape.text),
    )
    expect(end.objects.map((object) => object.id)).toEqual(
      end.objects.map((_, index) => `o${index + 1}`),
    )
    expect(end.request.ids.get('o1')).toBe('n60')
    expect(end.request.pictured?.shapes).toHaveLength(200)
    // a page that fits says nothing of it
    const few = buildBoardRequest(board, new Set(), 'Tidy', [], {
      x: 0,
      y: 0,
      width: 10,
      height: 10,
    })
    expect(JSON.parse(few.user).board).not.toHaveProperty('omitted')
  })

  it('reads a page that fits in its own order, and counts a turned object by the room it takes', () => {
    // more text than a request carries: the first objects of the page keep theirs, on screen or not
    const wordy = Array.from({ length: 30 }, (_, at) => ({
      ...note,
      id: `w${at}`,
      x: at * 300,
      y: 0,
      text: `${at} ${'word '.repeat(190)}`,
    }))
    const page = { title: 'Wordy', shapes: wordy }
    const atEnd = { x: 29 * 300 - 100, y: -100, width: 600, height: 600 }
    expect(buildBoardRequest(page, new Set(), 'Tidy', [], atEnd).user).toBe(
      buildBoardRequest(page, new Set(), 'Tidy', []).user.replace(
        '"objects"',
        `"view":${JSON.stringify(atEnd)},"objects"`,
      ),
    )
    // a long bar turned upright reaches the screen its flat box lies beside
    const bar = {
      ...note,
      id: 'bar',
      x: 1000,
      y: 0,
      width: 2000,
      height: 20,
      rotation: 90,
      text: 'bar',
    }
    const many = [
      ...Array.from({ length: 200 }, (_, at) => ({
        ...note,
        id: `n${at}`,
        x: 1900,
        // nearer the screen than the bar's box as it lies flat
        y: -400,
        text: 'n',
      })),
      bar,
    ]
    const sent = buildBoardRequest({ title: 'Turned', shapes: many }, new Set(), 'Tidy', [], {
      x: 1900,
      y: -900,
      width: 200,
      height: 200,
    })
    expect([...sent.ids.values()]).toContain('bar')
  })

  it('names the lane a selected object stands in, the lane itself not selected', () => {
    const lane = {
      ...note,
      type: 'lane' as const,
      id: 'lane',
      x: 0,
      y: 0,
      width: 800,
      height: 300,
      text: 'Sales',
    }
    const step = { ...note, id: 'step', x: 100, y: 100, text: 'Quote' }
    const page = { title: 'Lanes', shapes: [lane, step] } as Titled
    const { objects } = JSON.parse(
      buildBoardRequest(page, new Set(['step']), 'Explain', [], {
        x: 0,
        y: 0,
        width: 900,
        height: 400,
      }).user,
    ).board
    expect(objects).toEqual([expect.objectContaining({ text: 'Quote', lane: 'Sales' })])
  })

  it('drops the objects farthest from the screen when the request is too long', () => {
    // control characters take six times their length once written
    const long = '\u0001'.repeat(50)
    const many = Array.from({ length: 200 }, (_, at) => ({
      ...note,
      id: `n${at}`,
      x: at * 300,
      y: 0,
      text: `${at} ${long}`,
    }))
    const view = { x: 199 * 300 - 100, y: -100, width: 600, height: 600 }
    const request = buildBoardRequest({ title: 'Long', shapes: many }, new Set(), 'Tidy', [], view)
    expect(request.user.length).toBeLessThanOrEqual(32000)
    const { objects, omitted } = JSON.parse(request.user).board as {
      objects: { id: string; text?: string }[]
      omitted: number
    }
    expect(omitted).toBe(200 - objects.length)
    expect(omitted).toBeGreaterThan(0)
    // what is left is the end of the page, the part on screen
    expect([...request.ids.values()]).toEqual(many.slice(omitted).map((shape) => shape.id))
    expect(objects.at(-1)!.text).toMatch(/^199 /)
  })

  it('sends a picture whole, no side past what a model reads', () => {
    expect(sentSize(800, 600)).toEqual({ width: 800, height: 600 })
    expect(sentSize(4096, 1024)).toEqual({ width: 1568, height: 392 })
    expect(sentSize(100, 3136)).toEqual({ width: 50, height: 1568 })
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
    const objects = JSON.parse(buildBoardPrompt(big, new Set(), 'Tidy', [])).board.objects as {
      id: string
      from?: string
      to?: string
    }[]
    const sent = new Set(objects.map((object) => object.id))
    expect(objects.length).toBeLessThan(big.shapes.length)
    const arrow = objects.find((object) => object.from)!
    expect(sent.has(arrow.from!)).toBe(true)
    expect(arrow.to).toBeUndefined()
  })

  it('says which page the objects are on, where the board has more than one', () => {
    const one = JSON.parse(buildBoardPrompt(board, new Set(), 'Summarize', []))
    expect(one.board).not.toHaveProperty('page')
    const page = { number: 2, of: 3, name: 'Risks' }
    const paged = JSON.parse(buildBoardPrompt({ ...board, page }, new Set(), 'Sum', []))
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
