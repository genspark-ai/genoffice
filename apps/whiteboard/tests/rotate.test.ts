import { describe, expect, it } from 'vitest'
import { connectTarget, followConnectors, outlinePoint } from '../src/renderer/connectors'
import { bounds, extent } from '../src/renderer/geometry'
import { snapTargets } from '../src/renderer/guides'
import {
  boxPoint,
  dragTurn,
  pivot,
  rotatable,
  rotateShapes,
  settled,
  stretched,
  turnable,
  turners,
  turnStep,
  withTurn,
} from '../src/renderer/rotate'
import { boardSchema, turnOf, type ArrowShape, type Shape } from '../src/shared/board'
import { onePage } from './one-page'

const shape = (id: string, type: string, x: number, y: number, extra: object = {}): Shape =>
  ({ id, type, x, y, width: 200, height: 100, color: '#ffffff', text: id, ...extra }) as Shape
const line = (id: string, type: 'arrow' | 'pen', extra: object = {}): Shape =>
  ({
    id,
    type,
    x: 0,
    y: 0,
    width: 100,
    height: 1,
    color: '#253247',
    points: [
      { x: 0, y: 0 },
      { x: 100, y: 0 },
    ],
    ...extra,
  }) as Shape
const near = (point: { x: number; y: number }, x: number, y: number) => {
  expect(point.x).toBeCloseTo(x, 3)
  expect(point.y).toBeCloseTo(y, 3)
}
const all = (shapes: Shape[]) => new Set(shapes.map((item) => item.id))

describe('Rotation', () => {
  it('turns boxes and pictures, and leaves frames, pools and lanes upright', () => {
    for (const type of ['note', 'text', 'ellipse', 'diamond', 'comment', 'rectangle', 'image'])
      expect(rotatable(shape('a', type, 0, 0))).toBe(true)
    for (const type of ['frame', 'pool', 'lane', 'arrow', 'pen'])
      expect(rotatable(shape('a', type, 0, 0))).toBe(false)
    expect(withTurn(shape('a', 'frame', 0, 0), 30)).not.toHaveProperty('rotation')
  })

  it('keeps an angle between 0 and 360 and none when upright', () => {
    const box = shape('a', 'rectangle', 0, 0)
    expect(turnOf(withTurn(box, -90))).toBe(270)
    expect(turnOf(withTurn(box, 450))).toBe(90)
    expect(withTurn(withTurn(box, 30), 360)).not.toHaveProperty('rotation')
    expect(boardSchema.safeParse(onePage([withTurn(box, 33.3)])).success).toBe(true)
  })

  it('measures an object at an angle by the upright box around it', () => {
    const box = withTurn(shape('a', 'rectangle', 0, 0), 90)
    expect(extent(box)).toMatchObject({ x: 50, y: -50, width: 100, height: 200 })
    near(boxPoint(box, 0, 0), 150, -50)
    const tilted = extent(withTurn(shape('a', 'rectangle', 0, 0), 45))
    expect(tilted.width).toBeCloseTo(300 / Math.SQRT2)
    expect(bounds([box, shape('b', 'note', 300, 0)])).toMatchObject({ x: 50, y: -50, width: 450 })
  })

  it('turns one object about its middle and several about the middle of them all', () => {
    const a = shape('a', 'rectangle', 0, 0)
    const b = shape('b', 'note', 400, 0)
    const [alone] = rotateShapes([a], all([a]), 90)
    expect(alone).toMatchObject({ x: 0, y: 0, rotation: 90 })
    const [left, right] = rotateShapes([a, b], all([a, b]), 90, pivot([a, b]))
    expect(left).toMatchObject({ x: 200, y: -200, rotation: 90 })
    expect(right).toMatchObject({ x: 200, y: 200, rotation: 90 })
  })

  it('turns a loose line through its points and leaves an attached one to its objects', () => {
    const free = line('l', 'arrow')
    const [turned] = rotateShapes([free], all([free]), 90) as ArrowShape[]
    expect(turned).toMatchObject({ x: 50, y: -50 })
    near(turned.points[1], 0, 100)
    const held = line('h', 'arrow', { from: 'a' })
    expect(rotateShapes([held], all([held]), 90)).toEqual([held])
    expect(turnable([held])).toBe(false)
    const [stroke] = rotateShapes([line('p', 'pen')], new Set(['p']), 180)
    expect(stroke).toMatchObject({ x: 0, width: 100 })
  })

  it('counts only what turns when it picks the middle to turn about', () => {
    const box = shape('a', 'rectangle', 0, 0)
    const picked = [box, shape('f', 'frame', 500, 500), line('h', 'arrow', { from: 'a' })]
    expect(turners(picked)).toEqual([box])
    expect(pivot(picked)).toEqual({ x: 100, y: 50 })
  })

  it('leaves locked objects and returns the list itself when nothing turns', () => {
    const shapes = [shape('a', 'rectangle', 0, 0, { locked: true }), shape('f', 'frame', 0, 0)]
    expect(rotateShapes(shapes, all(shapes), 45)).toBe(shapes)
    expect(rotateShapes([shape('a', 'note', 0, 0)], new Set(['a']), 360)).toHaveLength(1)
    expect(turnable(shapes)).toBe(false)
  })

  it('keeps the near corner in place when an object at an angle is resized', () => {
    const box = withTurn(shape('a', 'rectangle', 0, 0), 90)
    const corner = boxPoint(box, 0, 0)
    // dragging down the board makes a quarter-turned box wider
    const next = stretched(box, 0, 50, (value) => Math.max(16, value)) as Shape
    expect(next).toMatchObject({ width: 250, height: 100 })
    near(boxPoint(next, 0, 0), corner.x, corner.y)
    expect(stretched(shape('b', 'note', 5, 5), 10, 20, (value) => value)).toMatchObject({
      x: 5,
      y: 5,
      width: 210,
      height: 120,
    })
  })

  it('reads a drag as an angle and settles it', () => {
    expect(dragTurn({ x: 0, y: 0 }, { x: 0, y: -10 }, { x: 10, y: 0 })).toBeCloseTo(90)
    expect(settled(88, false)).toBe(90)
    expect(settled(37.4, false)).toBe(37)
    expect(settled(37.4, true)).toBe(30)
    expect(settled(-3, false)).toBe(0)
  })

  it('catches on a quarter turn only within four degrees of it', () => {
    expect(settled(94, false)).toBe(90)
    expect(settled(86, false)).toBe(90)
    expect(settled(95, false)).toBe(95)
    expect(settled(85, false)).toBe(85)
    expect(settled(176.2, false)).toBe(180)
    expect(settled(266, false)).toBe(270)
    // a full turn is upright again, from either side
    expect(settled(357, false)).toBe(0)
    expect(settled(363, false)).toBe(0)
    expect(settled(-88, false)).toBe(270)
    expect(settled(-40.6, false)).toBe(319)
  })

  it('steps by fifteen degrees with Shift, to the nearer step', () => {
    expect(settled(7.4, true)).toBe(0)
    expect(settled(7.6, true)).toBe(15)
    expect(settled(52, true)).toBe(45)
    expect(settled(53, true)).toBe(60)
    expect(settled(-20, true)).toBe(345)
    expect(settled(355, true)).toBe(0)
    // stepping does not catch on a quarter turn early
    expect(settled(80, true)).toBe(75)
  })

  it('reads a drag around the middle whichever way and however far out it goes', () => {
    const about = { x: 50, y: 50 }
    // a turn the other way settles on the same angle as the long way round
    expect(settled(dragTurn(about, { x: 50, y: 0 }, { x: 0, y: 50 }), false)).toBe(270)
    expect(dragTurn(about, { x: 50, y: 0 }, { x: 300, y: 50 })).toBeCloseTo(90)
    expect(dragTurn(about, { x: 50, y: 0 }, { x: 100, y: 0 })).toBeCloseTo(45)
    expect(dragTurn(about, { x: 50, y: 0 }, { x: 50, y: 0 })).toBe(0)
  })

  it('settles one object on its own angle and several on the turn they share', () => {
    // as the drag handler does: one object counts from where it stands
    const one = withTurn(shape('a', 'rectangle', 0, 0), 40)
    const dragged = 48
    const single = settled(turnOf(one) + dragged, false) - turnOf(one)
    expect(single).toBe(50)
    const [turned] = rotateShapes([one], new Set(['a']), single, pivot([one]))
    expect(turnOf(turned)).toBe(90)

    // several count from nothing, so each keeps its lean against the others
    const pair = [one, withTurn(shape('b', 'note', 400, 0), 10)]
    const ids = new Set(['a', 'b'])
    const shared = settled(dragged, false)
    expect(shared).toBe(48)
    const both = rotateShapes(pair, ids, shared, pivot(pair))
    expect(both.map(turnOf)).toEqual([88, 58])
    const quarter = rotateShapes(pair, ids, settled(87, false), pivot(pair))
    expect(quarter.map(turnOf)).toEqual([130, 100])
    near(pivot(quarter), pivot(pair).x, pivot(pair).y)
  })

  it('turns by a step for each key press, a quarter with Shift', () => {
    expect(turnStep(true, false)).toBe(15)
    expect(turnStep(false, false)).toBe(-15)
    expect(turnStep(true, true)).toBe(90)
    expect(turnStep(false, true)).toBe(-90)
    let shapes = [shape('a', 'rectangle', 0, 0)]
    const ids = new Set(['a'])
    for (let press = 0; press < 5; press++)
      shapes = rotateShapes(shapes, ids, turnStep(false, false), pivot(shapes))
    expect(turnOf(shapes[0])).toBe(285)
    shapes = rotateShapes(shapes, ids, turnStep(true, true), pivot(shapes))
    expect(turnOf(shapes[0])).toBe(15)
  })

  it('meets the outline of an object where it stands', () => {
    const box = withTurn(shape('a', 'rectangle', 0, 0), 90)
    // the long side now faces left and right, 50 from the middle, plus the gap
    near(outlinePoint(box, { x: 500, y: 50 }), 154, 50)
    near(outlinePoint(box, { x: 100, y: 500 }), 100, 154)
    expect(connectTarget([box], { x: 100, y: 140 })?.id).toBe('a')
    expect(connectTarget([box], { x: 10, y: 50 })).toBeUndefined()
  })

  it('has connectors follow an object that turns', () => {
    const a = shape('a', 'rectangle', 0, 0)
    const b = shape('b', 'rectangle', 600, 0)
    const link = line('l', 'arrow', { from: 'a', to: 'b' })
    const before = followConnectors([a, b, link])[2] as ArrowShape
    expect(before.x).toBeCloseTo(204)
    const after = followConnectors(rotateShapes([a, b, link], new Set(['a']), 90))[2] as ArrowShape
    expect(after.x).toBeCloseTo(154)
  })

  it('lines other objects up with the box around an object at an angle', () => {
    const box = withTurn(shape('a', 'rectangle', 0, 0), 90)
    expect(snapTargets([box], new Set()).x.map((target) => target.at)).toEqual([50, 100, 150])
  })
})
