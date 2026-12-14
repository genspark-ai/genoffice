import { describe, expect, it } from 'vitest'
import {
  blankBoard,
  boardSchema,
  encodeBoard,
  linkFrom,
  withColor,
  withoutEmptyText,
  type Board,
} from '../src/shared/board'
import { revisionCounter } from '../src/shared/revision'
import { worldPoint, zoomAt } from '../src/renderer/geometry'
import { withLink } from '../src/renderer/link'

describe('Whiteboard documents', () => {
  const board: Board = {
    ...blankBoard('\u9879\u76ee\u8ba8\u8bba'),
    shapes: [
      {
        type: 'note',
        id: 'note',
        x: -130,
        y: 28,
        width: 180,
        height: 150,
        color: '#fef08a',
        text: '\u7b2c\u4e00\u6b65\n\u7b2c\u4e8c\u6b65',
      },
      {
        type: 'pen',
        id: 'pen',
        x: 5,
        y: 7,
        width: 3,
        height: 8,
        color: '#253247',
        points: [
          { x: 0, y: 0 },
          { x: 2, y: 7 },
        ],
      },
    ],
  }

  it('round-trips editable shapes, coordinates and Unicode through the on-disk format', () => {
    expect(boardSchema.parse(JSON.parse(encodeBoard(board)))).toEqual(board)
  })

  it('rejects duplicate IDs, unsupported versions and external image URLs', () => {
    expect(() => encodeBoard({ ...board, shapes: [board.shapes[0], board.shapes[0]] })).toThrow()
    expect(() => encodeBoard({ ...board, version: 2 })).toThrow()
    expect(() =>
      encodeBoard({
        ...board,
        shapes: [{ ...board.shapes[0], type: 'image', src: 'https://example.com/file.png' }],
      }),
    ).toThrow()
  })

  it('keeps a web or mail address on an object, and no other kind', () => {
    const [note] = board.shapes
    const parse = (link: string) =>
      boardSchema.safeParse({ ...board, shapes: [{ ...note, link }] }).success
    expect(parse('https://example.com/a?b=1#c')).toBe(true)
    expect(parse('mailto:team@example.com')).toBe(true)
    for (const link of ['javascript:alert(1)', 'file:///etc/passwd', 'example.com', 'https://', ''])
      expect(parse(link)).toBe(false)
    expect(parse(`https://example.com/${'a'.repeat(2000)}`)).toBe(false)
  })

  it('reads a typed address as a web or mail address', () => {
    expect(linkFrom('  example.com/docs ')).toBe('https://example.com/docs')
    expect(linkFrom('http://example.com')).toBe('http://example.com')
    expect(linkFrom('team@example.com')).toBe('mailto:team@example.com')
    expect(linkFrom('mailto:team@example.com')).toBe('mailto:team@example.com')
    for (const typed of ['', '   ', 'javascript:alert(1)', 'file:///x', 'ftp://example.com', 'a b'])
      expect(linkFrom(typed)).toBeUndefined()
  })

  it('sets and removes the address of unlocked objects only', () => {
    const [note, second] = board.shapes
    const shapes = [note, { ...second, locked: true }]
    const ids = new Set(shapes.map((shape) => shape.id))
    const set = withLink(shapes, ids, 'https://example.com')
    expect(set.map((shape) => shape.link)).toEqual(['https://example.com', undefined])
    expect(withLink(set, ids, 'https://example.com')).toBe(set)
    const cleared = withLink(set, ids)
    expect(cleared[0]).not.toHaveProperty('link')
    expect(withLink(cleared, ids)).toBe(cleared)
  })

  it('keeps the point under the cursor in place when zooming', () => {
    const camera = { x: 45, y: -90, zoom: 2 }
    const cursor = { x: 220, y: 650 }
    expect(worldPoint(cursor, zoomAt(camera, cursor, 3))).toEqual(worldPoint(cursor, camera))
  })
})

describe('Empty text objects', () => {
  const text = (id: string, value: string) =>
    ({
      type: 'text',
      id,
      x: 0,
      y: 0,
      width: 220,
      height: 44,
      color: '#253247',
      text: value,
    }) as const
  const board: Board = {
    ...blankBoard('Board'),
    shapes: [text('kept', 'Plan'), text('blank', ' \n'), { ...text('note', ''), type: 'note' }],
  }

  it('drops a text object with nothing in it', () => {
    expect(withoutEmptyText(board, 'blank')?.shapes.map((item) => item.id)).toEqual([
      'kept',
      'note',
    ])
  })

  it('keeps text with content, other empty objects and unknown ids', () => {
    expect(withoutEmptyText(board, 'kept')).toBeUndefined()
    expect(withoutEmptyText(board, 'note')).toBeUndefined()
    expect(withoutEmptyText(board, 'missing')).toBeUndefined()
  })
})

describe('Board revisions', () => {
  it('gives a board its number back after undo, and a new number to every new board', () => {
    const saved = blankBoard('Board')
    const revisionOf = revisionCounter(saved)
    const edited = { ...saved, title: 'Edited' }
    expect(revisionOf(saved)).toBe(0)
    expect(revisionOf(edited)).toBe(1)
    expect(revisionOf({ ...saved })).toBe(2)
    expect(revisionOf(saved)).toBe(0)
    expect(revisionOf(edited)).toBe(1)
  })
})

describe('the look an imported drawing carries', () => {
  const drawn = {
    type: 'rectangle' as const,
    id: 'star',
    x: 0,
    y: 0,
    width: 40,
    height: 40,
    color: '#5b9bd5',
    text: '',
    stroke: 'none' as const,
    noFill: true,
    fontSize: 10.5,
    textColor: '#595959',
    outline: [{ d: 'M0.5 0L1 1L0 1Z' }, { d: 'M0 0C0.1 0.2 0.3 0.4 1 1', fill: 'none' as const }],
  }
  const board = (shape: unknown) => ({ ...blankBoard('Drawing'), shapes: [shape] })

  it('round-trips through a saved board', () => {
    const arrow = {
      type: 'arrow' as const,
      id: 'line',
      x: 0,
      y: 0,
      width: 10,
      height: 1,
      color: '#333333',
      strokeWidth: 1,
      ends: 'none' as const,
      points: [
        { x: 0, y: 0 },
        { x: 10, y: 0 },
      ],
    }
    const saved = JSON.parse(encodeBoard({ ...blankBoard('Drawing'), shapes: [drawn, arrow] }))
    expect(boardSchema.parse(saved).shapes).toEqual([drawn, arrow])
  })

  it('refuses an outline that is not plain path data', () => {
    const bad = { ...drawn, outline: [{ d: 'M0 0L1 1" onload="x' }] }
    expect(boardSchema.safeParse(board(bad)).success).toBe(false)
    expect(boardSchema.safeParse(board({ ...drawn, outline: [] })).success).toBe(false)
    expect(boardSchema.safeParse(board({ ...drawn, stroke: 'red' })).success).toBe(false)
  })

  it('fills a hollow shape when it is given a color', () => {
    const filled = withColor(drawn, '#fef08a')
    expect(filled).toMatchObject({ color: '#fef08a', stroke: 'none' })
    expect(filled).not.toHaveProperty('noFill')
  })

  it('holds imported looks, and drops a gradient when the object is given a color', () => {
    const gradient = {
      kind: 'linear',
      angle: 90,
      stops: [
        { offset: 0, color: '#ffffff' },
        { offset: 1, color: '#c0c0c0' },
      ],
    }
    const styled = {
      ...drawn,
      noFill: undefined,
      bold: true,
      italic: true,
      dash: 'dashDot',
      fillOpacity: 0.6,
      gradient,
      outline: [{ d: 'M0 0L1 1Z', opacity: 0.5, gradient }],
    }
    const parsed = boardSchema.parse(board(styled)).shapes[0]
    expect(parsed).toMatchObject({ bold: true, dash: 'dashDot', fillOpacity: 0.6, gradient })
    const recolored = withColor(parsed, '#fef08a')
    expect(recolored).not.toHaveProperty('gradient')
    expect(recolored).toMatchObject({ outline: [{ d: 'M0 0L1 1Z', opacity: 0.5 }] })
    expect(JSON.stringify(recolored)).not.toContain('gradient')
    expect(recolored).toMatchObject({ color: '#fef08a', fillOpacity: 0.6 })
    expect(withColor({ ...parsed, fillOpacity: 0 }, '#fef08a')).not.toHaveProperty('fillOpacity')
    const parts = [
      { d: 'M0 0L1 1Z', opacity: 0 },
      { d: 'M0 0L1 0Z', opacity: 0, fill: '#ff0000' },
    ]
    expect(withColor({ ...parsed, outline: parts }, '#fef08a')).toMatchObject({
      outline: [{ d: 'M0 0L1 1Z' }, parts[1]],
    })
    expect(
      (withColor({ ...parsed, outline: parts }, '#fef08a') as { outline: object[] }).outline[0],
    ).not.toHaveProperty('opacity')
    for (const bad of [
      { dash: 'wavy' },
      { fillOpacity: 2 },
      { gradient: { ...gradient, stops: gradient.stops.slice(1) } },
      { gradient: { ...gradient, stops: [{ offset: 0, color: 'url(#x)' }, gradient.stops[1]] } },
    ])
      expect(boardSchema.safeParse(board({ ...styled, ...bad })).success).toBe(false)
    const arrow = {
      type: 'arrow',
      id: 'line',
      x: 0,
      y: 0,
      width: 10,
      height: 1,
      color: '#333333',
      points: [
        { x: 0, y: 0 },
        { x: 10, y: 0 },
      ],
    }
    expect(boardSchema.safeParse(board({ ...arrow, head: 'oval' })).success).toBe(true)
    expect(boardSchema.safeParse(board({ ...arrow, head: 'star' })).success).toBe(false)
  })
})
