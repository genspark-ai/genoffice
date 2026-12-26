import { describe, expect, it } from 'vitest'
import { boardSchema, encodeBoard, type Shape } from '../src/shared/board'
import { readBoard } from '../src/shared/read-board'
import { onePage, pageShapes } from './one-page'
import { connectable, outlinePoint, routePoints } from '../src/renderer/connectors'
import {
  LIBRARY,
  SHAPE_SECTIONS,
  libraryShape,
  shapeDef,
  type OutlineDef,
  type ShapeName,
} from '../src/renderer/shape-library'

const names = Object.keys(LIBRARY) as ShapeName[]
const make = (name: ShapeName, x = 0, y = 0, width = 200, height = 100): Shape =>
  libraryShape(name, name, { x, y, width, height })
const outlined = names.filter((name) => 'outline' in LIBRARY[name])

function distanceToOutline(name: ShapeName, shape: Shape, point: { x: number; y: number }) {
  const outline = (LIBRARY[name] as OutlineDef).outline!(shape.width, shape.height)
  return Math.min(
    ...outline.map((a, index) => {
      const b = outline[(index + 1) % outline.length]
      const length = (b.x - a.x) ** 2 + (b.y - a.y) ** 2
      const px = point.x - shape.x
      const py = point.y - shape.y
      const t = Math.max(
        0,
        Math.min(1, ((px - a.x) * (b.x - a.x) + (py - a.y) * (b.y - a.y)) / length),
      )
      return Math.hypot(px - a.x - t * (b.x - a.x), py - a.y - t * (b.y - a.y))
    }),
  )
}

describe('shape library', () => {
  it('saves and reopens every library shape with its text, and lists each one in the panel', () => {
    const shapes = names.map((name) => ({ ...make(name), text: `Label ${name}` }))
    const saved = encodeBoard(onePage(shapes, 'Library'))
    const reopened = boardSchema.parse(JSON.parse(saved))
    expect(reopened.pages[0].shapes).toEqual(shapes)
    expect(reopened.version).toBe(2)
    expect(new Set(SHAPE_SECTIONS.flatMap((section) => section.shapes))).toEqual(new Set(names))
    for (const shape of reopened.pages[0].shapes) expect(connectable(shape)).toBe(true)
  })

  it('draws every entry as finite path data at any size', () => {
    for (const name of names)
      for (const [w, h] of [
        [150, 100],
        [16, 16],
        [40, 400],
      ]) {
        const def = LIBRARY[name]
        const data =
          'glyph' in def ? def.glyph.fill : `${def.path(w, h)}${def.detail?.(w, h) ?? ''}`
        expect(data).toMatch(/^M/)
        expect(data).not.toMatch(/NaN|Infinity|undefined/)
        const area = 'text' in def ? def.text?.(w, h) : undefined
        if (area) expect(area.width > 0 && area.height > 0).toBe(true)
      }
  })

  it('opens a file written before the library without changing it', () => {
    const old = {
      format: 'genoffice-whiteboard',
      version: 1,
      title: 'Old',
      shapes: [
        {
          id: 'r',
          type: 'rectangle',
          x: 0,
          y: 0,
          width: 150,
          height: 100,
          color: '#ffffff',
          text: 'R',
        },
        {
          id: 'e',
          type: 'ellipse',
          x: 200,
          y: 0,
          width: 150,
          height: 100,
          color: '#ffffff',
          text: '',
        },
        {
          id: 'd',
          type: 'diamond',
          x: 400,
          y: 0,
          width: 150,
          height: 100,
          color: '#fef08a',
          text: 'D',
        },
        {
          id: 'f',
          type: 'frame',
          x: 0,
          y: 200,
          width: 500,
          height: 300,
          color: '#ffffff',
          text: 'F',
        },
        {
          id: 'n',
          type: 'note',
          x: 20,
          y: 220,
          width: 180,
          height: 150,
          color: '#fef08a',
          text: 'N',
          group: 'g',
        },
        {
          id: 'c',
          type: 'comment',
          x: 220,
          y: 220,
          width: 150,
          height: 100,
          color: '#bfdbfe',
          text: 'C',
          locked: true,
        },
        {
          id: 't',
          type: 'text',
          x: 0,
          y: 600,
          width: 270,
          height: 55,
          color: '#ffffff',
          text: 'T',
        },
      ],
    }
    const opened = readBoard(old)
    expect(opened.title).toBe('Old')
    expect(opened.pages.map((page) => page.shapes)).toEqual([old.shapes])
    expect(JSON.parse(encodeBoard(opened)).pages[0].shapes).toEqual(old.shapes)
    expect(shapeDef(opened.pages[0].shapes[0])).toBeUndefined()
  })

  it('keeps a shape name it does not know and treats the object as a rectangle', () => {
    const future = { ...make('rectangle'), shape: 'hologram', text: 'Later' }
    const plain = { ...make('rectangle'), text: 'Later' }
    const [opened] = pageShapes([future])
    expect(opened).toEqual(future)
    expect(JSON.parse(encodeBoard(onePage([opened]))).pages[0].shapes[0].shape).toBe('hologram')
    expect(shapeDef(opened)).toBeUndefined()
    const toward = { x: 500, y: 300 }
    expect(outlinePoint(opened, toward)).toEqual(outlinePoint(plain, toward))
    expect(() => pageShapes([{ ...future, shape: 'x'.repeat(41) }])).toThrow()
    expect(() => pageShapes([{ ...make('ellipse'), shape: 7 }])).not.toThrow()
  })
})

describe('where connectors meet library shapes', () => {
  it('ends on the edge of a polygon outline, one gap away', () => {
    const triangle = make('triangle', 0, 0, 200, 100)
    // the right edge runs from the apex (100, 0) to (200, 100): y = x - 100
    const right = outlinePoint(triangle, { x: 1000, y: 50 })
    expect(right.y).toBe(50)
    expect(right.x).toBeCloseTo(154, 6)
    expect(outlinePoint(triangle, { x: 100, y: -500 })).toEqual({ x: 100, y: -4 })
    const data = make('data', 0, 0, 200, 100)
    // slant is 50: the left edge at mid height sits at x = 25
    expect(outlinePoint(data, { x: -1000, y: 50 }).x).toBeCloseTo(21, 6)
    const hexagon = make('preparation', 0, 0, 200, 100)
    expect(outlinePoint(hexagon, { x: 1000, y: 50 })).toEqual({ x: 204, y: 50 })
    const pentagon = make('offPage', 0, 0, 100, 100)
    expect(outlinePoint(pentagon, { x: 50, y: 900 })).toEqual({ x: 50, y: 104 })
  })

  it('follows the curve of rounded outlines', () => {
    const terminator = make('terminator', 0, 0, 200, 100)
    expect(outlinePoint(terminator, { x: -900, y: 50 })).toEqual({ x: -4, y: 50 })
    // toward the top-left corner the stadium is well inside its box
    const corner = outlinePoint(terminator, { x: -900, y: -425 })
    const fromArcCenter = Math.hypot(corner.x - 50, corner.y - 50)
    expect(fromArcCenter).toBeGreaterThan(50)
    expect(fromArcCenter).toBeLessThan(54.5)
    const database = make('database', 0, 0, 120, 120)
    expect(outlinePoint(database, { x: 60, y: -900 })).toEqual({ x: 60, y: -4 })
    expect(outlinePoint(database, { x: 60, y: 900 })).toEqual({ x: 60, y: 124 })
    const page = make('document', 0, 0, 200, 100)
    expect(outlinePoint(page, { x: 100, y: 900 })).toEqual({ x: 100, y: 92 })
    const delay = make('delay', 0, 0, 200, 100)
    expect(outlinePoint(delay, { x: 900, y: 50 })).toEqual({ x: 204, y: 50 })
    expect(outlinePoint(delay, { x: -900, y: 50 })).toEqual({ x: -4, y: 50 })
  })

  it('lands one gap outside the outline in every direction, for every outlined shape', () => {
    expect(outlined.length).toBeGreaterThanOrEqual(9)
    for (const name of outlined) {
      const shape = make(name, 40, -30, 180, 110)
      for (let step = 0; step < 24; step++) {
        const angle = (step * Math.PI) / 12 + 0.01
        const toward = { x: 130 + 900 * Math.cos(angle), y: 25 + 900 * Math.sin(angle) }
        const point = outlinePoint(shape, toward)
        const back = { x: point.x - 4 * Math.cos(angle), y: point.y - 4 * Math.sin(angle) }
        expect(distanceToOutline(name, shape, back)).toBeLessThan(2e-3)
      }
    }
  })

  it('uses the box for symbols and box-shaped entries, the built-in outline for aliases', () => {
    const toward = { x: 700, y: 400 }
    const plain = make('rectangle')
    for (const name of ['cloud', 'gear', 'rounded', 'predefined', 'process'] as const)
      expect(outlinePoint(make(name), toward)).toEqual(outlinePoint(plain, toward))
    expect(make('decision').type).toBe('diamond')
    expect(make('connector').type).toBe('ellipse')
    expect(outlinePoint(make('decision'), toward)).toEqual(outlinePoint(make('diamond'), toward))
  })

  it('ends an elbow connector on a slanted side rather than on the box', () => {
    const data = make('data', 0, 0, 200, 100)
    const next = { ...make('rectangle', 400, 0, 200, 100), id: 'next' }
    const points = routePoints(
      {
        id: 'a',
        type: 'arrow',
        x: 0,
        y: 0,
        width: 1,
        height: 1,
        color: '#253247',
        points: [
          { x: 0, y: 0 },
          { x: 1, y: 1 },
        ],
        from: data.id,
        to: 'next',
        route: 'elbow',
      },
      new Map([data, next].map((shape) => [shape.id, shape])),
    )
    expect(points[0].x).toBeCloseTo(179, 6)
    expect(points[0].y).toBe(50)
    expect(points[points.length - 1]).toEqual({ x: 396, y: 50 })
  })
})
