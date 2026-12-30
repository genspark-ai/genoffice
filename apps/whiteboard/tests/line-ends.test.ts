import { describe, expect, it } from 'vitest'
import { readVsdx, writeVsdx } from '@genoffice/vsdx-reader'
import { boardToVisio } from '../src/main/board-to-visio'
import { visioToBoard } from '../src/main/visio-to-board'
import { bendPath, followConnectors, routePoints, withBend } from '../src/renderer/connectors'
import { drawioShapes } from '../src/renderer/import/drawio'
import { endMark, trimmedHops, trimmedLine } from '../src/renderer/line-ends'
import { lookOf, styleOf, withLook, withStyle } from '../src/renderer/style'
import {
  ARROW_HEADS,
  lineEnds,
  shapeSchema,
  withLineEnds,
  type ArrowShape,
  type LineEnd,
  type Shape,
} from '../src/shared/board'
import { onePage } from './one-page'

const line = (extra: Partial<ArrowShape> = {}): ArrowShape => ({
  id: 'l',
  type: 'arrow',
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
})
const box = (id: string, x: number, y: number): Shape => ({
  id,
  type: 'rectangle',
  x,
  y,
  width: 100,
  height: 60,
  color: '#ffffff',
  text: '',
})
const MARKS: LineEnd[] = ['none', 'open', ...ARROW_HEADS]

describe('the ends of a line', () => {
  it('reads a line saved before an end had a mark of its own as it was drawn', () => {
    expect(lineEnds(line())).toEqual({ start: 'none', end: 'open' })
    expect(lineEnds(line({ ends: 'both', head: 'triangle' }))).toEqual({
      start: 'triangle',
      end: 'triangle',
    })
    expect(lineEnds(line({ ends: 'none', head: 'oval' }))).toEqual({ start: 'none', end: 'none' })
  })

  it('keeps every pair of marks, and keeps each pair one way', () => {
    for (const start of MARKS)
      for (const end of MARKS) {
        const marked = withLineEnds(line({ ends: 'both', head: 'oval', tail: 'one' }), start, end)
        expect(lineEnds(marked)).toEqual({ start, end })
        expect(shapeSchema.safeParse(marked).success).toBe(true)
        expect(withLineEnds(marked, start, end)).toEqual(marked)
      }
    // the plain arrow carries nothing, and a line with nothing at its start has no tail
    expect(withLineEnds(line({ tail: 'many' }), 'none', 'open')).toEqual(line())
    expect(withLineEnds(line(), 'none', 'many')).toEqual(line({ head: 'many' }))
    expect(withLineEnds(line(), 'diamond', 'none')).toEqual(line({ ends: 'none', tail: 'diamond' }))
  })

  it('sets one end without the other, and both together as before', () => {
    const one = withStyle(line(), { startHead: 'one' }) as ArrowShape
    expect(lineEnds(one)).toEqual({ start: 'one', end: 'open' })
    const many = withStyle(one, { endHead: 'zeroOrMany' }) as ArrowShape
    expect(lineEnds(many)).toEqual({ start: 'one', end: 'zeroOrMany' })
    expect(styleOf(many)).toMatchObject({ startHead: 'one', endHead: 'zeroOrMany', ends: 'both' })
    // "both" gives the start the head the end shows; a head goes to every end that has one
    expect(lineEnds(withStyle(line({ head: 'oval' }), { ends: 'both' }) as ArrowShape)).toEqual({
      start: 'oval',
      end: 'oval',
    })
    expect(lineEnds(withStyle(many, { head: 'triangle' }) as ArrowShape)).toEqual({
      start: 'triangle',
      end: 'triangle',
    })
    expect(lineEnds(withStyle(many, { ends: 'none' }) as ArrowShape)).toEqual({
      start: 'none',
      end: 'none',
    })
    // other parts of the same patch are kept
    expect(withStyle(line(), { startHead: 'oval', strokeWidth: 6 })).toMatchObject({
      tail: 'oval',
      strokeWidth: 6,
    })
    expect(withStyle(box('b', 0, 0), { startHead: 'oval' })).toBeUndefined()
  })

  it('hands both marks on with a look', () => {
    const from = line({ id: 'from', ends: 'none', tail: 'hollowDiamond' })
    const [, to] = withLook([from, line({ id: 'to' })], new Set(['to']), lookOf(from))
    expect(lineEnds(to as ArrowShape)).toEqual({ start: 'hollowDiamond', end: 'none' })
  })

  it('stops the line short of a hollow mark and of a cross, and of no other', () => {
    const tip = { x: 100, y: 0 }
    const from = { x: 0, y: 0 }
    for (const kind of [
      'open',
      'triangle',
      'oval',
      'diamond',
      'bar',
      'one',
      'onlyOne',
      'many',
    ] as const)
      expect(endMark(kind, tip, from, 10).inset).toBe(0)
    const hollow = endMark('hollowTriangle', tip, from, 10)
    expect(hollow.polygon?.hollow).toBe(true)
    // the line ends on the head's back edge
    expect(hollow.polygon!.points[1].x).toBeCloseTo(100 - hollow.inset)
    const ring = endMark('zeroOrMany', tip, from, 10)
    const round = endMark('hollowOval', tip, from, 10)
    expect(round.circle).toMatchObject({ hollow: true, x: 100 - round.inset / 2 })
    // a bar stands across the tip, a cross short of it
    expect(endMark('bar', tip, from, 10).strokes[0].map((point) => point.x)).toEqual([100, 100])
    // the line stops in the middle of a cross, which reaches the tip
    const cross = endMark('cross', tip, from, 10)
    expect(cross.strokes).toHaveLength(2)
    expect(Math.max(...cross.strokes.flat().map((point) => point.x))).toBeCloseTo(100)
    expect((cross.strokes[0][0].x + cross.strokes[0][1].x) / 2).toBeCloseTo(100 - cross.inset)
    expect(ring.circle).toMatchObject({ hollow: true, y: 0 })
    expect(ring.circle!.x - ring.circle!.r).toBeCloseTo(100 - ring.inset)
    // the ring's near side is joined to the tip again
    expect(ring.strokes[0]).toEqual([{ x: ring.circle!.x + ring.circle!.r, y: 0 }, tip])
    // a mark turns with the line it ends
    const down = endMark('one', { x: 0, y: 100 }, from, 10)
    expect(down.strokes[0].map((point) => point.y)).toEqual([93, 93])
    expect(trimmedLine([from, { x: 50, y: 0 }, tip], 10, 20)).toEqual([
      { x: 10, y: 0 },
      { x: 50, y: 0 },
      { x: 80, y: 0 },
    ])
    // a run shorter than its mark keeps a stub
    expect(trimmedLine([from, { x: 10, y: 0 }], 0, 50)[1].x).toBeCloseTo(1)
    // a hop stays over its crossing on the shortened line, and one in a cut end is left out
    const whole = [from, tip]
    expect(trimmedHops(whole, whole, [5, 50], 8)).toEqual([5, 50])
    expect(trimmedHops(whole, trimmedLine(whole, 10, 20), [15, 50, 85], 8)).toEqual([40])
  })

  it("reads draw.io's end markers, hollow ones and the entity-relationship set", async () => {
    const edge = (style: string, y: number) =>
      `<mxCell id="e${y}" style="${style}" edge="1" parent="1"><mxGeometry relative="1" as="geometry"><mxPoint x="0" y="${y}" as="sourcePoint"/><mxPoint x="100" y="${y}" as="targetPoint"/></mxGeometry></mxCell>`
    const source = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>${[
      'startArrow=ERone;endArrow=ERmany',
      'startArrow=diamond;startFill=0;endArrow=none',
      'endArrow=block;endFill=0',
      'startArrow=ERzeroToOne;endArrow=ERoneToMany',
      'startArrow=ERmandOne;endArrow=ERzeroToMany',
      'startArrow=oval;endArrow=classic',
      'startArrow=oval;startFill=0;endArrow=cross',
      'startArrow=dash;endArrow=circle',
    ]
      .map((style, index) => edge(style, index * 50))
      .join('')}</root></mxGraphModel>`
    let next = 0
    const shapes = (await drawioShapes(source, () => `s${next++}`))!
    expect(shapes.map((shape) => lineEnds(shape as ArrowShape))).toEqual([
      { start: 'one', end: 'many' },
      // a lone mark at the start is the end of the line turned round
      { start: 'none', end: 'hollowDiamond' },
      { start: 'none', end: 'hollowTriangle' },
      { start: 'zeroOrOne', end: 'oneOrMany' },
      { start: 'onlyOne', end: 'zeroOrMany' },
      { start: 'oval', end: 'open' },
      { start: 'hollowOval', end: 'cross' },
      { start: 'bar', end: 'oval' },
    ])
  })

  it('writes a Visio drawing the mark each end has, and reads the same ends back', async () => {
    const board = onePage(
      [
        line({ id: 'a', head: 'hollowTriangle', tail: 'hollowDiamond' }),
        line({ id: 'b', y: 50, head: 'many', tail: 'one' }),
        line({ id: 'c', y: 100, ends: 'none', tail: 'oval' }),
      ],
      'ends',
    )
    const [page] = boardToVisio(board).pages
    expect(
      page.items.flatMap((item) =>
        'beginArrow' in item
          ? [
              {
                beginArrow: item.beginArrow,
                endArrow: item.endArrow,
                beginHead: item.beginHead,
                endHead: item.endHead,
              },
            ]
          : [],
      ),
    ).toEqual([
      { beginArrow: true, endArrow: true, beginHead: 'hollowDiamond', endHead: 'hollowTriangle' },
      { beginArrow: true, endArrow: true, beginHead: 'one', endHead: 'many' },
      { beginArrow: true, endArrow: false, beginHead: 'oval', endHead: undefined },
    ])
    // a mark Visio has none of is written as its nearest
    const [near] = boardToVisio(
      onePage(
        [
          line({ id: 'a', head: 'cross', tail: 'hollowOval' }),
          line({ id: 'b', y: 50, head: 'bar' }),
        ],
        'near',
      ),
    ).pages
    expect(
      near.items.flatMap((item) => ('beginArrow' in item ? [[item.beginHead, item.endHead]] : [])),
    ).toEqual([
      ['oval', undefined],
      [undefined, 'one'],
    ])
    const marks: [ArrowShape['head'], ArrowShape['tail']][] = [
      ['hollowTriangle', 'hollowDiamond'],
      ['zeroOrMany', 'onlyOne'],
      ['oneOrMany', 'zeroOrOne'],
      ['many', 'one'],
      ['triangle', 'open'],
    ]
    const drawn = onePage(
      marks.map(([head, tail], i) => line({ id: `m${i}`, y: i * 50, head, tail })),
      'ends',
    )
    const doc = await readVsdx(await writeVsdx(boardToVisio(drawn).pages, { title: 'ends' }))
    const back = visioToBoard(doc, { title: 'ends' }).board.pages[0].shapes as ArrowShape[]
    expect(back.map((arrow) => lineEnds(arrow))).toEqual(
      marks.map(([head, tail]) => ({ start: tail, end: head })),
    )
  })
})

describe('the bends of a straight line', () => {
  const held = line({ from: 'a', to: 'b' })
  const shapes = followConnectors([box('a', 0, 0), box('b', 400, 0), held])
  const routed = shapes[2] as ArrowShape
  const path = (arrow: ArrowShape, all: Shape[] = shapes) =>
    routePoints(arrow, new Map(all.map((shape) => [shape.id, shape])))

  it('pulls a bend out of a run, and its ends then leave toward it', () => {
    const bent = withBend(routed, shapes, 1, { x: 250, y: 200 }, true, 4)
    const after = followConnectors(shapes.map((shape) => (shape.id === 'l' ? bent : shape)))
    const points = path(after[2] as ArrowShape, after)
    expect(points).toHaveLength(3)
    expect(points[1]).toEqual({ x: 250, y: 200 })
    // the start now leaves the first box toward the bend, below its middle
    expect(points[0].y).toBeGreaterThan(30)
  })

  it('moves a bend, and drops one set back on the straight run', () => {
    const bent = withBend(routed, shapes, 1, { x: 250, y: 200 }, true, 4)
    const moved = withBend(bent, shapes, 1, { x: 300, y: -100 }, false, 4)
    expect(path(moved)[1]).toEqual({ x: 300, y: -100 })
    // the run between the boxes' middles, not the one between where the bent line leaves them
    const flat = withBend(moved, shapes, 1, { x: 250, y: 31 }, false, 4)
    expect(flat.points).toHaveLength(2)
    // a point pulled out within the slack is no bend either
    expect(withBend(routed, shapes, 1, { x: 250, y: 31 }, true, 4).points).toHaveLength(2)
  })

  it('bends each of several lines between two objects where it lies, and no loop the board draws', () => {
    const pair = followConnectors([
      box('a', 0, 0),
      box('b', 400, 0),
      line({ id: 'l', from: 'a', to: 'b' }),
      line({ id: 'm', from: 'a', to: 'b' }),
    ])
    const all = new Map(pair.map((shape) => [shape.id, shape]))
    const [upper, lower] = [pair[2], pair[3]].map((shape) => bendPath(shape as ArrowShape, all)!)
    // fanned out to either side of the line between the middles
    expect(upper[0].y).not.toBe(lower[0].y)
    const bent = withBend(pair[3] as ArrowShape, pair, 1, { x: 250, y: 200 }, true, 4)
    expect(bent.points).toHaveLength(3)
    expect(bent.y + bent.points[0].y).toBe(lower[0].y)
    // set back on its own run, to one side of the middles, it is no bend
    const middle = { x: (lower[0].x + lower[1].x) / 2, y: (lower[0].y + lower[1].y) / 2 }
    expect(withBend(bent, pair, 1, middle, false, 4).points).toHaveLength(2)

    const looped = followConnectors([box('a', 0, 0), line({ from: 'a', to: 'a' })])
    const round = new Map(looped.map((shape) => [shape.id, shape]))
    const loop = looped[1] as ArrowShape
    expect(loop.points.length).toBeGreaterThan(2)
    expect(bendPath(loop, round)).toBeUndefined()
    expect(withBend(loop, looped, 1, { x: 300, y: 300 }, false, 4)).toBe(loop)
    expect(bendPath(line({ route: 'elbow' }), round)).toBeUndefined()
  })

  it('leaves the ends and a full line as they are', () => {
    expect(withBend(routed, shapes, 0, { x: 0, y: 0 }, false, 4)).toBe(routed)
    expect(withBend(routed, shapes, 1, { x: 0, y: 0 }, false, 4)).toBe(routed)
    const full = line({
      points: Array.from({ length: 64 }, (_, index) => ({ x: index * 10, y: index % 2 })),
    })
    expect(withBend(full, [full], 1, { x: 5, y: 50 }, true, 4)).toBe(full)
  })
})
