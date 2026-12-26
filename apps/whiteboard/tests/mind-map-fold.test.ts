import { describe, expect, it } from 'vitest'
import { boardSchema, type ArrowShape, type Shape } from '../src/shared/board'
import { makeReplyShapes, parseBoardReply } from '../src/renderer/ai/board-assistant'
import { copyShapes } from '../src/renderer/arrange'
import { removeShapes } from '../src/renderer/connectors'
import { relayout } from '../src/renderer/ai/diagram-layout'
import {
  branchOf,
  kept,
  mindMapOf,
  revealed,
  subtopics,
  withFold,
  withLevel,
  withTopic,
} from '../src/renderer/mind-map'
import { boardToVisio } from '../src/main/board-to-visio'
import { onePage } from './one-page'

const drawn = () => {
  let next = 0
  const node = (id: string, text: string) => ({ id, text })
  const edge = (from: string, to: string) => ({ from, to })
  return makeReplyShapes(
    parseBoardReply(
      JSON.stringify({
        answer: '',
        groups: [],
        diagram: {
          layout: 'mindmap',
          nodes: [
            node('r', 'Launch'),
            node('a', 'Market'),
            node('b', 'Build'),
            node('c', 'Sell'),
            node('a1', 'Ads'),
            node('a2', 'Event'),
            node('a11', 'Search'),
            node('b1', 'Code'),
          ],
          edges: [
            edge('r', 'a'),
            edge('r', 'b'),
            edge('r', 'c'),
            edge('a', 'a1'),
            edge('a', 'a2'),
            edge('a1', 'a11'),
            edge('b', 'b1'),
          ],
        },
      }),
    ),
    { x: 100, y: 50 },
    () => `n${++next}`,
  )
}
const named = (shapes: readonly Shape[], text: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === text)!
const texts = (shapes: readonly Shape[]) =>
  shapes.flatMap((shape) => ('text' in shape && shape.type !== 'arrow' ? [shape.text] : [])).sort()
const fold = (shapes: Shape[], text: string, collapsed = true) =>
  withFold(shapes, named(shapes, text).id, collapsed)!
const valid = (shapes: Shape[]) => expect(boardSchema.safeParse(onePage(shapes)).success).toBe(true)
const overlap = (a: Shape, b: Shape) =>
  a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height

describe('a collapsed topic of a mind map', () => {
  const tidy = (shapes: Shape[]) => {
    const topics = shapes.filter((shape) => shape.type !== 'arrow')
    expect(topics.some((a) => topics.some((b) => a !== b && overlap(a, b)))).toBe(false)
  }

  it('keeps its subtopics and their lines off the page', () => {
    const before = drawn()
    const shapes = fold(before, 'Market')
    valid(shapes)
    // three subtopics and the three lines to them
    expect(shapes).toHaveLength(before.length - 6)
    expect(texts(shapes)).toEqual(['Build', 'Code', 'Launch', 'Market', 'Sell'])
    const market = named(shapes, 'Market')
    expect(texts(branchOf(market))).toEqual(['Ads', 'Event', 'Search'])
    expect(branchOf(market).filter((shape) => shape.type === 'arrow')).toHaveLength(3)
    expect(subtopics(shapes, market.id)).toEqual({
      count: 3,
      left: subtopics(before, market.id)!.left,
    })
    expect(texts(kept(shapes))).toEqual(['Ads', 'Event', 'Search'])
    // nothing on the page is joined to what went
    const ids = new Set(shapes.map((shape) => shape.id))
    for (const shape of shapes)
      if (shape.type === 'arrow') expect(ids.has(shape.from!) && ids.has(shape.to!)).toBe(true)
    expect(mindMapOf(shapes, market.id)).toBeTruthy()
  })

  it('lets the map close up, and opens to the layout it had', () => {
    const before = drawn()
    const side = (shapes: Shape[], text: string) =>
      Math.sign(named(shapes, text).x - named(shapes, 'Launch').x)
    const beside = ['Build', 'Sell'].find((text) => side(before, text) === side(before, 'Market'))!
    const gap = (shapes: Shape[]) => Math.abs(named(shapes, beside).y - named(shapes, 'Market').y)
    const shut = fold(before, 'Market')
    expect(gap(shut)).toBeLessThan(gap(before))
    expect(relayout(shut, new Set())).toBe(shut)
    const open = fold(shut, 'Market', false)
    valid(open)
    expect(open).toHaveLength(before.length)
    expect(named(open, 'Market').folded).toBeUndefined()
    tidy(open)
    for (const shape of before) {
      const now = open.find((item) => item.id === shape.id)!
      expect({ x: now.x, y: now.y }).toEqual({ x: shape.x, y: shape.y })
    }
    expect(mindMapOf(open, named(open, 'Search').id)).toBeTruthy()
  })

  it('opens beside itself after it was moved, on a map or off one', () => {
    const shut = fold(drawn(), 'Market').map((shape) =>
      'text' in shape && shape.text === 'Market' ? { ...shape, y: shape.y - 400 } : shape,
    )
    tidy(fold(shut, 'Market', false))
    // alone on a page it is no mind map: the branch comes back where it was from the topic
    const alone = [{ ...named(shut, 'Market'), x: 5000, y: 5000 }]
    const open = withFold(alone, alone[0].id, false)!
    valid(open)
    expect(texts(open)).toEqual(['Ads', 'Event', 'Market', 'Search'])
    const ids = new Set(open.map((shape) => shape.id))
    for (const shape of open)
      if (shape.type === 'arrow') expect(ids.has(shape.from!) && ids.has(shape.to!)).toBe(true)
    expect(Math.abs(named(open, 'Ads').x - 5000)).toBeLessThan(600)
    tidy(open)
    // and does not collapse there again
    expect(withFold(open, alone[0].id, true)).toBeUndefined()
  })

  it('keeps a collapsed topic inside another, still collapsed', () => {
    const inner = fold(drawn(), 'Ads')
    expect(texts(inner)).not.toContain('Search')
    const outer = fold(inner, 'Market')
    expect(texts(outer)).toEqual(['Build', 'Code', 'Launch', 'Market', 'Sell'])
    expect(subtopics(outer, named(outer, 'Market').id)?.count).toBe(3)
    expect(texts(kept(outer))).toEqual(['Ads', 'Event', 'Search'])
    const open = fold(outer, 'Market', false)
    expect(texts(open)).toEqual(['Ads', 'Build', 'Code', 'Event', 'Launch', 'Market', 'Sell'])
    expect(named(open, 'Ads').folded).toHaveLength(2)
    // found all the way down, it is brought back on the page
    const search = kept(outer).find((shape) => 'text' in shape && shape.text === 'Search')!
    const found = revealed(outer, search.id)
    expect(texts(found)).toContain('Search')
    expect(kept(found)).toHaveLength(0)
    tidy(found)
    expect(revealed(open, named(open, 'Ads').id)).toBe(open)
  })

  it('keeps everything but itself at the centre', () => {
    const before = drawn()
    const shut = fold(before, 'Launch')
    expect(shut).toHaveLength(1)
    expect(subtopics(shut, shut[0].id)?.count).toBe(7)
    expect(fold(shut, 'Launch', false)).toHaveLength(before.length)
  })

  it('has nothing to do on a topic with no subtopics, or one that is as asked', () => {
    const before = drawn()
    expect(withFold(before, named(before, 'Sell').id, true)).toBeUndefined()
    expect(withFold(before, named(before, 'Market').id, false)).toBeUndefined()
    const shut = fold(before, 'Market')
    expect(withFold(shut, named(shut, 'Market').id, true)).toBeUndefined()
    expect(subtopics(before, named(before, 'Sell').id)).toBeUndefined()
    expect(withFold(before, 'nothing', true)).toBeUndefined()
  })

  it('opens to take a new subtopic, or a topic moved under it', () => {
    let made = 0
    const shut = fold(drawn(), 'Market')
    const added = withTopic(shut, named(shut, 'Market').id, false, () => `m${++made}`)!
    expect(named(added.shapes, 'Market').folded).toBeUndefined()
    expect(texts(added.shapes)).toContain('Event')
    expect(added.shapes.some((shape) => shape.id === added.topic)).toBe(true)

    const ads = fold(drawn(), 'Ads')
    const moved = withLevel(ads, named(ads, 'Event').id, false)!
    expect(named(moved, 'Ads').folded).toBeUndefined()
    expect(texts(moved)).toContain('Search')
    const line = moved.find(
      (shape): shape is ArrowShape =>
        shape.type === 'arrow' && shape.to === named(moved, 'Event').id,
    )!
    expect(line.from).toBe(named(moved, 'Ads').id)
  })

  it('is removed, copied and moved as one object, its branch with it', () => {
    const shut = fold(drawn(), 'Market')
    const market = named(shut, 'Market')
    // removed: nothing of the branch is left, and nothing comes back
    const gone = removeShapes(shut, new Set([market.id]))
    expect(texts(gone)).toEqual(['Build', 'Code', 'Launch', 'Sell'])
    expect(kept(gone)).toHaveLength(0)
    // copied: the copy keeps a branch of its own, under ids of its own
    let made = 0
    const [copy] = copyShapes([market], { x: 0, y: 900 }, () => `c${++made}`)
    const board = [...shut, copy]
    valid(board)
    expect(texts(branchOf(copy))).toEqual(['Ads', 'Event', 'Search'])
    const used = new Set([...shut, ...kept(shut)].map((shape) => shape.id))
    for (const shape of [copy, ...kept([copy])]) expect(used.has(shape.id)).toBe(false)
    const lines = branchOf(copy).filter((shape): shape is ArrowShape => shape.type === 'arrow')
    const own = new Set([copy.id, ...branchOf(copy).map((shape) => shape.id)])
    for (const line of lines) expect(own.has(line.from!) && own.has(line.to!)).toBe(true)
    // both open on one page
    const open = withFold(withFold(board, copy.id, false)!, market.id, false)!
    valid(open)
    expect(texts(open).filter((text) => text === 'Ads')).toHaveLength(2)
    expect(new Set(open.map((shape) => shape.id)).size).toBe(open.length)
  })

  it('takes a line from its branch to another object along, and back if that object is there', () => {
    const before = drawn()
    const ads = named(before, 'Ads')
    const sample = before.find((shape): shape is ArrowShape => shape.type === 'arrow')!
    const { ends: _ends, ...headed } = sample
    const held = { ...ads, id: 'held', text: 'Held', x: ads.x + 900, locked: true } as Shape
    const out = { ...headed, id: 'out', from: ads.id, to: 'held' } as Shape
    const joined = [...before, held, out]
    const shut = fold(joined, 'Market')
    expect(shut.some((shape) => shape.id === 'out')).toBe(false)
    expect(shut.some((shape) => shape.id === 'held')).toBe(true)
    const open = fold(shut, 'Market', false)
    expect(open.find((shape) => shape.id === 'out')).toMatchObject({ from: ads.id, to: 'held' })
    // the object went meanwhile: the line comes back with that end loose
    const less = fold(
      shut.filter((shape) => shape.id !== 'held'),
      'Market',
      false,
    )
    valid(less)
    const loose = less.find((shape): shape is ArrowShape => shape.id === 'out')!
    expect(loose.from).toBe(ads.id)
    expect(loose.to).toBeUndefined()
  })

  it('is written to Visio as it is seen: without the branch it keeps', () => {
    const before = drawn()
    const whole = boardToVisio(boardSchema.parse(onePage(before))).pages[0].items
    const shut = boardToVisio(boardSchema.parse(onePage(fold(before, 'Market')))).pages[0].items
    expect(whole).toHaveLength(before.length)
    expect(shut).toHaveLength(before.length - 6)
  })

  it('is kept by the file, and what it keeps is checked as any object', () => {
    const shut = fold(drawn(), 'Market')
    const read = boardSchema.parse(JSON.parse(JSON.stringify(onePage(shut))))
    expect(read.pages[0].shapes).toEqual(shut)
    const bad = shut.map((shape) =>
      shape.folded ? { ...shape, folded: [{ id: 'x', type: 'nothing' }] } : shape,
    )
    expect(boardSchema.safeParse(onePage(bad as Shape[])).success).toBe(false)
  })

  it('is copied with every line it keeps joined as it was', () => {
    const before = drawn()
    const sample = before.find((shape): shape is ArrowShape => shape.type === 'arrow')!
    const { ends: _ends, ...headed } = sample
    const search = named(before, 'Search')
    const held = { ...search, id: 'held', text: 'Held', x: search.x + 900, locked: true } as Shape
    const out = { ...headed, id: 'out', from: search.id, to: 'held' } as Shape
    // the line from Search is kept in Ads, which is kept in Market
    const shut = fold(fold([...before, held, out], 'Ads'), 'Market')
    const market = named(shut, 'Market')
    let made = 0
    const copies = copyShapes([market, named(shut, 'Held')], { x: 0, y: 900 }, () => `c${++made}`)
    const open = revealed(
      copies,
      kept(copies).find((shape) => 'text' in shape && shape.text === 'Search')!.id,
    )
    const line = open.find(
      (shape): shape is ArrowShape => shape.type === 'arrow' && shape.to === named(open, 'Held').id,
    )!
    expect(line.from).toBe(named(open, 'Search').id)
    // without the object at its other end, that end is loose
    const [alone] = copyShapes([market], { x: 0, y: 900 }, () => `d${++made}`)
    const lines = kept([alone]).filter((shape): shape is ArrowShape => shape.type === 'arrow')
    expect(lines.filter((shape) => !shape.to)).toHaveLength(1)
  })

  it('stays as it is when locked, and keeps its branch to itself', () => {
    const before = drawn()
    const shut = fold(before, 'Market').map((shape) =>
      shape.folded ? { ...shape, locked: true } : shape,
    )
    expect(withFold(shut, named(shut, 'Market').id, false)).toBeUndefined()
    expect(kept(shut, true)).toHaveLength(0)
    expect(kept(shut)).toHaveLength(6)
  })

  it('shares the ids of the page with what it keeps', () => {
    const shut = fold(drawn(), 'Market')
    const twin = { ...named(shut, 'Sell'), id: branchOf(named(shut, 'Market'))[0].id }
    expect(boardSchema.safeParse(onePage([...shut, twin])).success).toBe(false)
  })
})
