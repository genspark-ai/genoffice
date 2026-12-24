import { describe, expect, it } from 'vitest'
import {
  afterStampMoves,
  liftedStampAnnot,
  liftedStamps,
  movedRect,
  movesWritten,
  pictureTurn,
  savedStampDrawing,
  savedStampKey,
  stampMovesOf,
} from '../src/renderer/saved-stamp'
import { toSavedShape } from '../src/renderer/shape-hit'
import type { SavedShapeAnnot } from '../src/renderer/shape-hit'

type Rect = [number, number, number, number]
const PNG = { image: 'PNG', rot: 0 }

const annot = toSavedShape(
  { id: '9R', annotationType: 13, rect: [100, 500, 300, 700], hasAppearance: true },
  2,
)!

describe('a stamp of the file shown as a drawing', () => {
  it('stands for that stamp wherever it is moved', () => {
    const at = movedRect(annot.rect, 20, -30)
    expect(at).toEqual([120, 470, 320, 670])
    const drawing = savedStampDrawing(annot, PNG, at)
    expect(drawing).toEqual({
      kind: 'image',
      pageIndex: 2,
      image: 'PNG',
      rect: at,
      saved: { objNum: 9, rect: [100, 500, 300, 700], pictureRot: 0 },
    })
    expect(liftedStampAnnot(drawing)).toMatchObject({
      pageIndex: 2,
      objNum: 9,
      type: 'stamp',
      rect: [100, 500, 300, 700],
    })
    expect([...liftedStamps([{ id: 'a', input: drawing }], 2, [annot])]).toEqual([annot])
  })

  it('is not what a stamp placed in this session is', () => {
    const { saved: _saved, ...fresh } = savedStampDrawing(annot, PNG)
    expect(liftedStampAnnot(fresh)).toBeNull()
  })

  it('has a picture key that changes with the stamp, not with rounding noise', () => {
    expect(savedStampKey({ ...annot, rect: [100.001, 500, 300, 700] })).toBe(savedStampKey(annot))
    expect(savedStampKey({ ...annot, rect: [101, 500, 300, 700] })).not.toBe(savedStampKey(annot))
  })

  it('turns its picture with the page, from the rotation the picture was drawn for', () => {
    const drawn = savedStampDrawing(annot, { image: 'PNG', rot: 90 })
    expect(pictureTurn(drawn, 90)).toBe(0)
    expect(pictureTurn(drawn, 180)).toBe(90)
    expect(pictureTurn(drawn, 0)).toBe(270)
    // a rotation that was saved is the page's own now: the total is what counts
    expect(pictureTurn(drawn, 450)).toBe(0)
  })

  it('leaves a picture placed in this session as it was placed', () => {
    const { saved: _saved, ...fresh } = savedStampDrawing(annot, PNG)
    expect(pictureTurn(fresh, 90)).toBe(0)
    expect(pictureTurn({ ...fresh, saved: { objNum: 9, rect: annot.rect } }, 90)).toBe(0)
  })
})

describe('stamps lifted while a save renumbers the file', () => {
  const shape = (objNum: number, type: SavedShapeAnnot['type'], rect: Rect): SavedShapeAnnot => ({
    pageIndex: 2,
    objNum,
    type,
    rect,
    outline: { paths: [], box: rect },
  })
  const lifted = [{ id: 'a', input: savedStampDrawing(annot, PNG, [0, 0, 50, 50]) }]

  it('are found by their rect under a new number', () => {
    const renumbered = shape(31, 'stamp', [100.4, 500, 300, 700])
    const other = shape(32, 'stamp', [400, 100, 500, 200])
    expect([...liftedStamps(lifted, 2, [other, renumbered])]).toEqual([renumbered])
  })

  it('do not hide a shape that took the old number', () => {
    const square = shape(9, 'square', [100, 500, 300, 700])
    const elsewhere = shape(9, 'stamp', [10, 10, 60, 60])
    expect(liftedStamps(lifted, 2, [square, elsewhere]).size).toBe(0)
  })

  it('pick the stamp with the number among stamps on the same rect', () => {
    const twin = shape(8, 'stamp', annot.rect)
    expect([...liftedStamps(lifted, 2, [twin, annot])]).toEqual([annot])
    expect(liftedStamps(lifted, 3, [twin, annot]).size).toBe(0)
  })
})

describe('a delete queued while a save moves the stamp', () => {
  const to: Rect = [50, 400, 350, 700]
  const moves = stampMovesOf([
    { id: 'a', input: savedStampDrawing(annot, PNG, to) },
    { id: 'b', input: { kind: 'image', pageIndex: 2, image: 'PNG', rect: [0, 0, 9, 9] } },
  ])

  it('follows the stamp to the rect the save wrote', () => {
    expect(moves).toEqual([{ pageIndex: 2, from: annot.rect, to }])
    const queued = liftedStampAnnot(savedStampDrawing(annot, PNG, to))!
    expect(afterStampMoves(queued, moves)).toMatchObject({ rect: to, outline: { box: to } })
  })

  it('leaves other annotations where they are', () => {
    const square = { ...annot, type: 'square' as const }
    expect(afterStampMoves(square, moves)).toBe(square)
    const elsewhere = { ...annot, pageIndex: 3 }
    expect(afterStampMoves(elsewhere, moves)).toBe(elsewhere)
    const apart = { ...annot, rect: [110, 500, 310, 700] as Rect }
    expect(afterStampMoves(apart, moves)).toBe(apart)
  })

  it('stays on the old rect when the save could not make the move', () => {
    expect(movesWritten(moves, [{ pageIndex: 2, rect: annot.rect }])).toEqual([])
    expect(movesWritten(moves, [{ pageIndex: 1, rect: annot.rect }])).toEqual(moves)
  })
})
