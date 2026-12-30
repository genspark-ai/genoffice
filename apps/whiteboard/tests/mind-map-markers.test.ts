import { describe, expect, it } from 'vitest'
import type { Shape } from '../src/shared/board'
import { shapeSchema } from '../src/shared/board'
import {
  labelsOf,
  markedWords,
  markerName,
  marksWidth,
  withMarker,
} from '../src/shared/mind-markers'
import { diagramShapes } from '../src/renderer/ai/diagram-layout'
import { withBoundary, withLabels, withMark, withParent, withTopic } from '../src/renderer/mind-map'
import { labelRoom, labelRows, layoutOf } from '../src/renderer/shape-layout'

const ids = (prefix: string) => {
  let next = 0
  return () => `${prefix}${++next}`
}
const map = () =>
  diagramShapes(
    {
      layout: 'mindmap',
      nodes: ['Plan', 'A', 'B', 'C', 'A1', 'A2'].map((text) => ({
        id: text,
        text,
        shape: 'rounded',
      })),
      edges: [
        { from: 'Plan', to: 'A' },
        { from: 'Plan', to: 'B' },
        { from: 'Plan', to: 'C' },
        { from: 'A', to: 'A1' },
        { from: 'A', to: 'A2' },
      ],
    },
    { x: 0, y: 0 },
    ids('n'),
  )
const named = (shapes: readonly Shape[], text: string) =>
  shapes.find((shape) => shape.type !== 'arrow' && shape.text === text)!
const overlaps = (shapes: readonly Shape[]) => {
  const boxes = shapes
    .filter((shape) => shape.type !== 'arrow' && shape.type !== 'frame')
    .map((shape) => ({ ...shape, height: shape.height + labelRoom(shape) }))
  return boxes.flatMap((a, i) =>
    boxes
      .slice(i + 1)
      .filter(
        (b) =>
          a.x < b.x + b.width &&
          b.x < a.x + a.width &&
          a.y < b.y + b.height &&
          b.y < a.y + a.height,
      )
      .map((b) => [a.text, b.text]),
  )
}

describe('the markers and labels of a topic', () => {
  it('takes one marker of a group, and gives up the one it is given again', () => {
    expect(withMarker(undefined, 'priority-1')).toEqual(['priority-1'])
    expect(withMarker(['priority-1', 'flag-red'], 'priority-3')).toEqual(['priority-3', 'flag-red'])
    expect(withMarker(['priority-1', 'flag-red'], 'star-blue')).toEqual([
      'priority-1',
      'flag-red',
      'star-blue',
    ])
    expect(withMarker(['priority-1', 'flag-red'], 'flag-red')).toEqual(['priority-1'])
    // a marker of no group known stands beside any other
    expect(withMarker(['idea'], 'bell')).toEqual(['idea', 'bell'])
  })

  it('reads labels typed in one line and an icon by the name of the marker it is', () => {
    expect(labelsOf(' urgent, q3 ,,urgent;  two  words ')).toEqual(['urgent', 'q3', 'two words'])
    expect(labelsOf('')).toEqual([])
    expect(markerName('full-3')).toBe('priority-3')
    expect(markerName('button_ok')).toBe('task-done')
    expect(markerName('idea')).toBe('idea')
  })

  it('reads as signs and a line of words where they cannot be drawn', () => {
    expect(markedWords('Site', ['priority-2', 'task-done'], ['urgent', 'q3'])).toBe(
      '2\uFE0F\u20E3\u2705 Site\n\u{1F3F7} urgent \u00B7 q3',
    )
    expect(markedWords('Site', undefined, undefined)).toBe('Site')
  })

  it('widens a topic by its markers and sets its words past them', () => {
    const shapes = map()
    const a = named(shapes, 'A')
    const marked = withMark(shapes, [a.id], 'priority-1')!
    const now = named(marked, 'A')
    expect(now.marks).toEqual(['priority-1'])
    expect(now.width).toBe(a.width + marksWidth(1))
    expect(shapeSchema.safeParse(now).success).toBe(true)
    expect(layoutOf(now).area.x - layoutOf(a).area.x).toBe(marksWidth(1))
    expect(layoutOf(now).area.width).toBe(layoutOf(a).area.width)
    expect(overlaps(marked)).toEqual([])
    // another of the group takes its place, the same again takes it off
    const other = withMark(marked, [a.id], 'priority-4')!
    expect(named(other, 'A')).toMatchObject({ marks: ['priority-4'], width: now.width })
    const off = withMark(other, [a.id], 'priority-4')!
    expect(named(off, 'A').marks).toBeUndefined()
    expect(named(off, 'A').width).toBe(a.width)
  })

  it('puts a marker on every topic picked, and takes it off only when they all carry it', () => {
    const shapes = map()
    const picked = [named(shapes, 'A').id, named(shapes, 'B').id]
    const one = withMark(shapes, [picked[0]], 'flag-red')!
    const both = withMark(one, picked, 'flag-red')!
    expect(picked.map((id) => both.find((shape) => shape.id === id)!.marks)).toEqual([
      ['flag-red'],
      ['flag-red'],
    ])
    const none = withMark(both, picked, 'flag-red')!
    expect(picked.map((id) => none.find((shape) => shape.id === id)!.marks)).toEqual([
      undefined,
      undefined,
    ])
    // an object that is no topic of a mind map takes none, but gives up one it still carries
    const loose: Shape = { ...named(shapes, 'A'), id: 'loose', x: 5000, y: 5000 }
    expect(withMark([...shapes, loose], ['loose'], 'flag-red')).toBeUndefined()
    const stale = [...shapes, { ...loose, marks: ['flag-red'] }]
    expect(
      withMark(stale, ['loose'], 'flag-red')!.find((shape) => shape.id === 'loose')!.marks,
    ).toBe(undefined)
  })

  it('makes room under a topic for its labels', () => {
    const shapes = map()
    const a1 = named(shapes, 'A1')
    const gap = named(shapes, 'A2').y - a1.y
    const labelled = withLabels(shapes, [a1.id], ['urgent', 'q3'])!
    const now = named(labelled, 'A1')
    expect(now.labels).toEqual(['urgent', 'q3'])
    expect(shapeSchema.safeParse(now).success).toBe(true)
    expect(named(labelled, 'A2').y - now.y).toBe(gap + labelRoom(now))
    expect(overlaps(labelled)).toEqual([])
    expect(withLabels(labelled, [a1.id], ['urgent', 'q3'])).toBeUndefined()
    const bare = withLabels(labelled, [a1.id], [])!
    expect(named(bare, 'A1').labels).toBeUndefined()
    expect(named(bare, 'A2').y - named(bare, 'A1').y).toBe(gap)
    // a boundary goes around the labels too
    const around = withBoundary(labelled, [a1.id], ids('f'))!
    const frame = around.shapes.find((shape) => shape.id === around.frame)!
    expect(frame.y + frame.height).toBeGreaterThanOrEqual(now.y + now.height + labelRoom(now))
  })

  it('keeps the labels of a topic within its width, in as many rows as they take', () => {
    const shapes = map()
    const a1 = named(shapes, 'A1')
    const long = 'a label much longer than the topic it is under could ever hold in one row'
    const many = withLabels(shapes, [a1.id], ['urgent', 'q3', 'waiting on legal', long])!
    const now = named(many, 'A1')
    const rows = labelRows(now)
    expect(rows.every((row) => row.x >= 0 && row.x + row.width <= now.width)).toBe(true)
    expect(new Set(rows.map((row) => row.y)).size).toBeGreaterThan(1)
    expect(rows.at(-1)!.text.endsWith('\u2026')).toBe(true)
    expect(now.labels!.at(-1)).toBe(long)
    expect(labelRoom(now)).toBe(rows.at(-1)!.y + 18 - now.height)
    expect(overlaps(many)).toEqual([])
    const around = withBoundary(many, [a1.id], ids('f'))!
    const frame = around.shapes.find((shape) => shape.id === around.frame)!
    expect(frame.y + frame.height).toBeGreaterThanOrEqual(now.y + now.height + labelRoom(now))
  })

  it('gives a new topic beside a marked one, or a new parent of it, none of its markers', () => {
    const shapes = map()
    const a1 = named(shapes, 'A1')
    const marked = withLabels(withMark(shapes, [a1.id], 'priority-1')!, [a1.id], ['urgent'])!
    const beside = withTopic(marked, a1.id, true, ids('t'))!
    const fresh = beside.shapes.find((shape) => shape.id === beside.topic)!
    expect(fresh).toMatchObject({ width: a1.width })
    expect(fresh.marks ?? fresh.labels).toBeUndefined()
    const over = withParent(marked, a1.id, ids('p'))!
    const parent = over.shapes.find((shape) => shape.id === over.topic)!
    expect(parent).toMatchObject({ width: a1.width })
    expect(parent.marks ?? parent.labels).toBeUndefined()
    expect(named(over.shapes, 'A1')).toMatchObject({ marks: ['priority-1'], labels: ['urgent'] })
  })
})
