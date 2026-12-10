import { describe, expect, it } from 'vitest'
import { blankBoard, boardSchema, encodeBoard, type Board } from '../src/shared/board'
import { worldPoint, zoomAt } from '../src/renderer/geometry'

describe('Whiteboard documents', () => {
  const board: Board = {
    ...blankBoard('项目讨论'),
    shapes: [
      {
        type: 'note',
        id: 'note',
        x: -130,
        y: 28,
        width: 180,
        height: 150,
        color: '#fef08a',
        text: '第一步\n第二步',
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

  it('keeps the point under the cursor in place when zooming', () => {
    const camera = { x: 45, y: -90, zoom: 2 }
    const cursor = { x: 220, y: 650 }
    expect(worldPoint(cursor, zoomAt(camera, cursor, 3))).toEqual(worldPoint(cursor, camera))
  })
})
