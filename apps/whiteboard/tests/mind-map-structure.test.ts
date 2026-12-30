import { describe, expect, it } from 'vitest'
import { MAX_PAGE_OBJECTS, type ArrowShape, type Shape } from '../src/shared/board'
import { diagramShapes, placeAmong } from '../src/renderer/ai/diagram-layout'
import {
  branchWith,
  copyOf,
  dropUnder,
  mindMapOf,
  neighbour,
  structureOf,
  subtopics,
  withDrop,
  withFold,
  withLevel,
  withParent,
  withStructure,
  withTopic,
  withoutBranches,
} from '../src/renderer/mind-map'

const ids = (prefix: string) => {
  let next = 0
  return () => `${prefix}${++next}`
}
const map = () =>
  diagramShapes(
    {
      layout: 'mindmap',
      nodes: ['Plan', 'A', 'B', 'C', 'D', 'A1', 'A2', 'A11', 'B1'].map((text) => ({
        id: text,
        text,
        shape: 'rounded',
      })),
      edges: [
        { from: 'Plan', to: 'A' },
        { from: 'Plan', to: 'B' },
        { from: 'Plan', to: 'C' },
        { from: 'Plan', to: 'D' },
        { from: 'A', to: 'A1' },
        { from: 'A', to: 'A2' },
        { from: 'A1', to: 'A11' },
        { from: 'B', to: 'B1' },
      ],
    },
    { x: 0, y: 0 },
    ids('n'),
  )
const named = (shapes: readonly Shape[], text: string) =>
  shapes.find((shape) => shape.type !== 'arrow' && shape.text === text)!
const mid = (shape: Shape) => ({ x: shape.x + shape.width / 2, y: shape.y + shape.height / 2 })
const at = (shapes: readonly Shape[], text: string) => mid(named(shapes, text))
const lineTo = (shapes: readonly Shape[], text: string) =>
  shapes.find(
    (shape): shape is ArrowShape => shape.type === 'arrow' && shape.to === named(shapes, text).id,
  )!
const overlaps = (shapes: readonly Shape[]) => {
  const boxes = shapes.filter((shape) => shape.type !== 'arrow')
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
const put = (structure: 'right' | 'left' | 'org' | 'tree' | 'timeline' | 'fishbone') => {
  const shapes = map()
  return withStructure(shapes, named(shapes, 'A').id, structure)!
}

describe('the structure of a mind map', () => {
  it('is kept on the central topic, and a map to both sides has none', () => {
    const shapes = map()
    expect(structureOf(shapes, named(shapes, 'A1').id)).toBe('map')
    const org = put('org')
    expect(named(org, 'Plan').structure).toBe('org')
    expect(structureOf(org, named(org, 'B1').id)).toBe('org')
    expect(withStructure(org, named(org, 'Plan').id, 'org')).toBeUndefined()
    const back = withStructure(org, named(org, 'Plan').id, 'map')!
    expect(named(back, 'Plan').structure).toBeUndefined()
    expect(overlaps(back)).toEqual([])
  })

  it('leaves the central topic where it is', () => {
    const shapes = map()
    for (const structure of ['right', 'left', 'org', 'tree', 'timeline', 'fishbone'] as const) {
      const next = put(structure)
      expect(named(next, 'Plan').x).toBe(named(shapes, 'Plan').x)
      expect(named(next, 'Plan').y).toBe(named(shapes, 'Plan').y)
      expect(overlaps(next)).toEqual([])
      expect(mindMapOf(next, named(next, 'Plan').id)!.parent.size).toBe(8)
    }
  })

  it('puts every topic to one side in a logic chart, in the order they were', () => {
    const right = put('right')
    for (const text of ['A', 'B', 'C', 'D', 'A1', 'B1'])
      expect(at(right, text).x).toBeGreaterThan(at(right, 'Plan').x)
    expect(['A', 'B', 'C', 'D'].map((text) => at(right, text).y)).toEqual(
      ['A', 'B', 'C', 'D'].map((text) => at(right, text).y).sort((a, b) => a - b),
    )
    const left = put('left')
    for (const text of ['A', 'B', 'C', 'D', 'A11'])
      expect(at(left, text).x).toBeLessThan(at(left, 'Plan').x)
    expect(at(left, 'A11').x).toBeLessThan(at(left, 'A1').x)
  })

  it('sets an org chart out level by level under the central topic', () => {
    const org = put('org')
    const row = ['A', 'B', 'C', 'D'].map((text) => at(org, text))
    expect(new Set(row.map((point) => point.y)).size).toBe(1)
    expect(row[0].y).toBeGreaterThan(at(org, 'Plan').y)
    expect(row.map((point) => point.x)).toEqual(row.map((point) => point.x).sort((a, b) => a - b))
    expect(at(org, 'A1').y).toBeGreaterThan(at(org, 'A').y)
    expect(at(org, 'A11').y).toBeGreaterThan(at(org, 'A1').y)
    expect(lineTo(org, 'A').axis).toBe('vertical')
    const start = lineTo(org, 'A').y + lineTo(org, 'A').points[0].y
    const foot = named(org, 'Plan').y + named(org, 'Plan').height
    expect(Math.abs(start - foot)).toBeLessThan(6)
  })

  it('sets a tree out as a list, each topic set in under the one above', () => {
    const tree = put('tree')
    const order = ['Plan', 'A', 'A1', 'A11', 'A2', 'B', 'B1', 'C', 'D']
    expect(order.map((text) => named(tree, text).y)).toEqual(
      order.map((text) => named(tree, text).y).sort((a, b) => a - b),
    )
    expect(named(tree, 'A').x).toBe(named(tree, 'D').x)
    expect(named(tree, 'A').x).toBeGreaterThan(named(tree, 'Plan').x)
    expect(named(tree, 'A11').x).toBeGreaterThan(named(tree, 'A1').x)
    const line = lineTo(tree, 'A1')
    expect(line.toAt).toEqual({ x: 0, y: 0.5 })
    expect(line.fromAt?.y).toBe(1)
    // down the trunk, then across to the topic
    const path = line.points.map((point) => ({ x: line.x + point.x, y: line.y + point.y }))
    expect(path).toHaveLength(3)
    expect(path[1].x).toBeCloseTo(path[0].x, 0)
    expect(path[1].y).toBeCloseTo(path[2].y, 0)
  })

  it('frees the ends of the branches when a tree becomes a map again', () => {
    const tree = put('tree')
    const back = withStructure(tree, named(tree, 'Plan').id, 'map')!
    expect(lineTo(back, 'A1').fromAt).toBeUndefined()
    expect(lineTo(back, 'A1').toAt).toBeUndefined()
    const sides = ['A', 'B', 'C', 'D'].map((text) => at(back, text).x < at(back, 'Plan').x)
    expect(sides).toEqual([false, false, true, true])
  })

  it('adds a topic where the structure has the next one', () => {
    const add = (shapes: Shape[], text: string, sibling: boolean) => {
      const out = withTopic(shapes, named(shapes, text).id, sibling, ids('new'))!
      return { shapes: out.shapes, made: out.shapes.find((shape) => shape.id === out.topic)! }
    }
    const right = add(put('right'), 'Plan', false)
    expect(mid(right.made).x).toBeGreaterThan(at(right.shapes, 'Plan').x)
    expect(mid(right.made).y).toBeGreaterThan(at(right.shapes, 'D').y)
    const left = add(put('left'), 'Plan', false)
    expect(mid(left.made).x).toBeLessThan(at(left.shapes, 'Plan').x)
    const org = add(put('org'), 'B', true)
    expect(mid(org.made).y).toBe(at(org.shapes, 'B').y)
    expect(mid(org.made).x).toBeGreaterThan(at(org.shapes, 'B').x)
    expect(mid(org.made).x).toBeLessThan(at(org.shapes, 'C').x)
    const under = add(put('org'), 'A', false)
    expect(mid(under.made).x).toBeGreaterThan(at(under.shapes, 'A2').x)
    expect(under.made.y).toBe(named(under.shapes, 'A2').y)
    const tree = add(put('tree'), 'A', true)
    expect(tree.made.x).toBe(named(tree.shapes, 'A').x)
    expect(tree.made.y).toBeGreaterThan(named(tree.shapes, 'A2').y)
    expect(tree.made.y).toBeLessThan(named(tree.shapes, 'B').y)
    expect(overlaps(tree.shapes)).toEqual([])
  })

  it('moves a topic a level up or down in the order of the structure', () => {
    const org = put('org')
    const up = withLevel(org, named(org, 'A2').id, true)!
    const main = mindMapOf(up, named(up, 'Plan').id)!.children.get(named(up, 'Plan').id)!
    expect(main).toContain(named(up, 'A2').id)
    expect(at(up, 'A2').x).toBeGreaterThan(at(up, 'A').x)
    expect(at(up, 'A2').x).toBeLessThan(at(up, 'B').x)
    const down = withLevel(org, named(org, 'B').id, false)!
    expect(mindMapOf(down, named(down, 'B').id)!.parent.get(named(down, 'B').id)).toBe(
      named(down, 'A').id,
    )
    expect(at(down, 'B').x).toBeGreaterThan(at(down, 'A2').x)
  })

  it('drops a dragged topic under the topic above the place', () => {
    const org = put('org')
    const c = named(org, 'C')
    const below = { x: mid(c).x, y: c.y + c.height + 60 }
    expect(dropUnder(org, named(org, 'B1').id, below)).toBe(c.id)
    const dropped = withDrop(org, named(org, 'B1').id, below)!
    expect(at(dropped, 'B1').y).toBeGreaterThan(at(dropped, 'C').y)
    expect(mindMapOf(dropped, c.id)!.children.get(c.id)).toEqual([named(dropped, 'B1').id])
    const tree = put('tree')
    const b = named(tree, 'B')
    const d = named(tree, 'D')
    // set in under B it hangs from B; at B's own depth it goes after B under the central topic
    const inside = { x: b.x + 40 + d.width / 2, y: b.y + b.height + 4 }
    expect(dropUnder(tree, d.id, inside)).toBe(b.id)
    const beside = { x: b.x + d.width / 2, y: named(tree, 'B1').y + named(tree, 'B1').height + 4 }
    expect(dropUnder(tree, named(tree, 'A2').id, beside)).toBe(named(tree, 'Plan').id)
    const moved = withDrop(tree, named(tree, 'A2').id, beside)!
    expect(named(moved, 'A2').y).toBeGreaterThan(named(moved, 'B1').y)
    expect(named(moved, 'A2').y).toBeLessThan(named(moved, 'C').y)
    expect(named(moved, 'A2').x).toBe(named(moved, 'B').x)
  })

  it('walks an org chart across and a tree up and down', () => {
    const org = put('org')
    const go = (shapes: Shape[], text: string, key: 'left' | 'right' | 'up' | 'down') => {
      const to = neighbour(shapes, named(shapes, text).id, key)
      return shapes.find((shape) => shape.id === to)?.text
    }
    expect(go(org, 'Plan', 'down')).toBe('A')
    expect(go(org, 'A', 'right')).toBe('B')
    expect(go(org, 'B', 'left')).toBe('A')
    expect(go(org, 'B', 'up')).toBe('Plan')
    expect(go(org, 'B', 'down')).toBe('B1')
    const tree = put('tree')
    expect(go(tree, 'Plan', 'down')).toBe('A')
    expect(go(tree, 'A', 'down')).toBe('B')
    expect(go(tree, 'A', 'right')).toBe('A1')
    expect(go(tree, 'A1', 'left')).toBe('A')
    expect(go(tree, 'A', 'up')).toBe('Plan')
    expect(go(tree, 'B', 'up')).toBe('A')
  })

  it('keeps collapsed topics collapsed and lays out what they keep', () => {
    const shapes = map()
    const shut = withFold(shapes, named(shapes, 'A').id, true)!
    const org = withStructure(shut, named(shut, 'Plan').id, 'org')!
    expect(named(org, 'A').folded).toBeDefined()
    expect(subtopics(org, named(org, 'A').id)).toMatchObject({ count: 3, below: 0.5 })
    const open = withFold(org, named(org, 'A').id, false)!
    expect(at(open, 'A1').y).toBeGreaterThan(at(open, 'A').y)
    expect(at(open, 'A1').x).toBeLessThan(at(open, 'A2').x)
    expect(overlaps(open)).toEqual([])
  })

  it('leaves the central topic where it is when a map with collapsed topics changes structure', () => {
    const shapes = map()
    const shut = withFold(shapes, named(shapes, 'A').id, true)!
    const home = named(shut, 'Plan')
    for (const structure of ['org', 'tree', 'left'] as const) {
      const next = withStructure(shut, home.id, structure)!
      expect([named(next, 'Plan').x, named(next, 'Plan').y]).toEqual([home.x, home.y])
    }
  })

  it('changes structure on a page with no room to open what its collapsed topics keep', () => {
    const shapes = map()
    const shut = withFold(shapes, named(shapes, 'A').id, true)!
    const filler = Array.from({ length: MAX_PAGE_OBJECTS - shut.length }, (_, index) => ({
      ...named(shut, 'D'),
      id: `filler${index}`,
      x: 5000,
      y: 5000 + index,
      locked: true,
    }))
    const full = [...shut, ...filler]
    expect(withFold(full, named(full, 'A').id, false)).toBeUndefined()
    const org = withStructure(full, named(full, 'Plan').id, 'org')!
    expect(org).toHaveLength(MAX_PAGE_OBJECTS)
    expect(named(org, 'A').folded).toBeDefined()
    expect(at(org, 'B').y).toBeGreaterThan(at(org, 'Plan').y)
  })

  it('takes a drop below a tall branch of an org chart under the lowest topic of it', () => {
    let org = put('org')
    const mint = ids('deep')
    let last = named(org, 'A11').id
    for (let level = 0; level < 5; level++) {
      const made = withTopic(org, last, false, mint)!
      org = made.shapes
      last = made.topic
    }
    const low = org.find((shape) => shape.id === last)!
    expect(low.y - named(org, 'A').y).toBeGreaterThan(320)
    const b1 = named(org, 'B1').id
    expect(dropUnder(org, b1, { x: mid(low).x, y: low.y + low.height + 60 })).toBe(last)
  })

  it('keeps the structure on a branch copied out of the map', () => {
    const org = put('org')
    const branch = copyOf(org, new Set([named(org, 'A').id]))
    expect(named(branch, 'A').structure).toBe('org')
    expect(named(branch, 'A1').structure).toBeUndefined()
    const whole = copyOf(org, new Set([named(org, 'Plan').id]))
    expect(whole.filter((shape) => shape.structure).map((shape) => shape.text)).toEqual(['Plan'])
  })

  it('puts a new parent topic in the place of the topic it takes', () => {
    const org = put('org')
    const out = withParent(org, named(org, 'B').id, ids('p'))!
    const made = out.shapes.find((shape) => shape.id === out.topic)!
    expect(mid(made).x).toBeGreaterThan(at(out.shapes, 'A').x)
    expect(mid(made).x).toBeLessThan(at(out.shapes, 'C').x)
    expect(at(out.shapes, 'B').y).toBeGreaterThan(mid(made).y)
    expect(overlaps(out.shapes)).toEqual([])
  })

  it('picks the topic beside a deleted one across the row of an org chart', () => {
    const org = put('org')
    const next = (text: string) => {
      const out = withoutBranches(org, new Set([named(org, text).id]))!
      return org.find((shape) => shape.id === out.next)?.text
    }
    expect(next('B')).toMatch(/^[AC]$/)
    expect(next('D')).toBe('C')
    expect(next('A1')).toBe('A2')
    expect(next('B1')).toBe('B')
  })

  // the main topics as the structure of the map reads them from where they stand
  const mainOrder = (shapes: Shape[]) => {
    const plan = named(shapes, 'Plan')
    const place = placeAmong(structureOf(shapes, plan.id)!, true, mid(plan))
    return mindMapOf(shapes, plan.id)!
      .children.get(plan.id)!
      .map((id) => shapes.find((shape) => shape.id === id)!)
      .sort((a, b) => place(mid(a)) - place(mid(b)))
      .map((shape) => shape.text)
  }
  const pathOf = (shapes: readonly Shape[], text: string) => {
    const line = lineTo(shapes, text)
    return line.points.map((point) => ({ x: line.x + point.x, y: line.y + point.y }))
  }

  it('sets a timeline out along a line, the lists above and below it in turn', () => {
    const line = put('timeline')
    const row = ['A', 'B', 'C', 'D'].map((text) => at(line, text))
    for (const point of row) expect(point.y).toBeCloseTo(at(line, 'Plan').y, 0)
    expect(row.map((point) => point.x)).toEqual(row.map((point) => point.x).sort((a, b) => a - b))
    expect(row[0].x).toBeGreaterThan(at(line, 'Plan').x)
    expect(at(line, 'A1').y).toBeLessThan(at(line, 'A').y)
    expect(at(line, 'A2').y).toBeLessThan(at(line, 'A').y)
    expect(at(line, 'A1').y).toBeLessThan(at(line, 'A2').y)
    expect(at(line, 'B1').y).toBeGreaterThan(at(line, 'B').y)
    expect(at(line, 'A11').x).toBeGreaterThan(at(line, 'A1').x)
    expect(at(line, 'A11').y).toBeCloseTo(at(line, 'A1').y, 0)
    // the line to a later main topic runs on behind the ones before it
    expect(lineTo(line, 'D').route).toBe('straight')
    expect(line.indexOf(lineTo(line, 'D'))).toBeLessThan(line.indexOf(named(line, 'A')))
    expect(pathOf(line, 'D')).toHaveLength(2)
    expect(lineTo(line, 'A1').fromAt?.y).toBe(0)
    expect(lineTo(line, 'B1').fromAt?.y).toBe(1)
  })

  it('sets a fishbone out on bones off a spine, the topics under one along its bone', () => {
    const fish = put('fishbone')
    const spine = at(fish, 'Plan').y
    expect(at(fish, 'A').y).toBeLessThan(spine)
    expect(at(fish, 'B').y).toBeGreaterThan(spine)
    expect(at(fish, 'C').y).toBeLessThan(spine)
    expect(at(fish, 'D').y).toBeGreaterThan(spine)
    // a main topic stands at the far end of its bone, past what is under it
    expect(at(fish, 'A').y).toBeLessThan(at(fish, 'A1').y)
    expect(at(fish, 'A1').y).toBeLessThan(at(fish, 'A2').y)
    expect(at(fish, 'B').y).toBeGreaterThan(at(fish, 'B1').y)
    const bone = pathOf(fish, 'A')
    expect(bone).toHaveLength(3)
    expect(bone[1].y).toBeCloseTo(spine, 0)
    expect(bone[1].x).toBeLessThan(bone[2].x)
    // the line to a topic on the bone leaves it where the topic stands
    const rib = pathOf(fish, 'A2')
    expect(rib).toHaveLength(3)
    expect(rib[1].y).toBeCloseTo(at(fish, 'A2').y, 0)
    const lean = (bone[2].x - bone[1].x) / (bone[1].y - bone[2].y)
    expect((rib[1].x - bone[1].x) / (bone[1].y - rib[1].y)).toBeCloseTo(lean, 1)
    expect(mainOrder(fish)).toEqual(['A', 'B', 'C', 'D'])
  })

  it('keeps the order of the topics from one structure to the next', () => {
    let shapes = map()
    const order = ['A', 'B', 'C', 'D']
    for (const structure of [
      'fishbone',
      'timeline',
      'org',
      'tree',
      'left',
      'fishbone',
      'map',
    ] as const) {
      shapes = withStructure(shapes, named(shapes, 'Plan').id, structure)!
      expect(overlaps(shapes)).toEqual([])
    }
    const plan = named(shapes, 'Plan')
    const read = [...mainOrder(shapes)].sort((a, b) => {
      const side = (text: string) => Number(at(shapes, text).x < mid(plan).x)
      return side(a) - side(b) || at(shapes, a).y - at(shapes, b).y
    })
    expect(read).toEqual(order)
    // the lines the fishbone drew are elbows again, their ends free
    expect(lineTo(shapes, 'A').route).toBe('elbow')
    expect(
      pathOf(shapes, 'A2').every(
        (point, index, all) =>
          !index || point.x === all[index - 1].x || point.y === all[index - 1].y,
      ),
    ).toBe(true)
    expect(lineTo(shapes, 'A2').fromAt).toBeUndefined()
  })

  it('reads the main topics of a fishbone in their order whatever their heights', () => {
    const fishbone = put('fishbone')
    const tall = fishbone.map((shape) =>
      shape.text === 'D' ? { ...shape, y: shape.y - (400 - shape.height) / 2, height: 400 } : shape,
    )
    const laid = withTopic(tall, named(tall, 'B1').id, true, ids('new'))!.shapes
    expect(named(laid, 'D').height).toBe(400)
    expect(mainOrder(laid)).toEqual(['A', 'B', 'C', 'D'])
    const right = withStructure(laid, named(laid, 'Plan').id, 'right')!
    expect(mainOrder(right)).toEqual(['A', 'B', 'C', 'D'])
    // a tall topic keeps clear of the next bone on its side
    const high = fishbone.map((shape) => (shape.text === 'C' ? { ...shape, height: 400 } : shape))
    expect(overlaps(withTopic(high, named(high, 'D').id, true, ids('more'))!.shapes)).toEqual([])
    // the bone of a topic tall for its width ends on its side, on the line through its middle
    const bone = lineTo(laid, 'D')
    const [foot, end] = [bone.points.at(-2)!, bone.points.at(-1)!].map((point) => ({
      x: bone.x + point.x,
      y: bone.y + point.y,
    }))
    expect(Math.abs(end.x - named(laid, 'D').x)).toBeLessThan(6)
    const lean = (at(laid, 'D').x - foot.x) / Math.abs(at(laid, 'D').y - foot.y)
    expect(Math.abs(end.x - foot.x - lean * Math.abs(end.y - foot.y))).toBeLessThan(6)
    expect(Math.abs(end.y - at(laid, 'D').y)).toBeLessThan(named(laid, 'D').height / 2 - 6)
    // a short topic comes out from under a tall one right after it, turned or not
    const turned = laid.map((shape) => (shape.text === 'D' ? { ...shape, rotation: 30 } : shape))
    for (const board of [laid, turned]) {
      const under = withTopic(board, named(board, 'D').id, false, ids('kid'))!
      const out = withLevel(under.shapes, under.topic, true)!
      expect(mainOrder(out)).toEqual(['A', 'B', 'C', 'D', ''])
      expect(mainOrder(withStructure(out, named(out, 'Plan').id, 'right')!)).toEqual(mainOrder(out))
    }
  })

  it('ends the bone of a turned topic on the line through its middle', () => {
    const fishbone = put('fishbone')
    for (const rotation of [90, 30]) {
      const turned = fishbone.map((shape) => (shape.text === 'A' ? { ...shape, rotation } : shape))
      const laid = withTopic(turned, named(turned, 'B1').id, true, ids('new'))!.shapes
      const middle = at(laid, 'A')
      const bone = pathOf(laid, 'A')
      const lean = (middle.x - bone[1].x) / (bone[1].y - middle.y)
      const off = (point: { x: number; y: number }) =>
        Math.abs(point.x - bone[1].x - lean * (bone[1].y - point.y))
      expect(lean).toBeCloseTo(0.5, 1)
      expect(off(bone[2])).toBeLessThan(6)
      expect(bone[2].y).toBeGreaterThan(middle.y)
      // the lines to the topics under it leave it along the bone as well
      for (const kid of ['A1', 'A2']) {
        const rib = pathOf(laid, kid)
        expect(off(rib[0])).toBeLessThan(6)
        expect(off(rib[1])).toBeLessThan(1)
      }
      // and nothing moves when the map is laid out again
      const again = withTopic(laid, named(laid, 'B1').id, true, ids('next'))!.shapes
      expect(lineTo(again, 'A').toAt).toEqual(lineTo(laid, 'A').toAt)
    }
  })

  it('adds, drops and walks the topics of a timeline and a fishbone', () => {
    for (const structure of ['timeline', 'fishbone'] as const) {
      const shapes = put(structure)
      const beside = withTopic(shapes, named(shapes, 'B').id, true, ids('new'))!
      const tree = mindMapOf(beside.shapes, beside.topic)!
      const plan = named(beside.shapes, 'Plan').id
      expect(tree.parent.get(beside.topic)).toBe(plan)
      const order = mainOrder(beside.shapes)
      expect(order.indexOf('')).toBe(order.indexOf('B') + 1)
      const last = withTopic(shapes, named(shapes, 'Plan').id, false, ids('new'))!
      expect(mainOrder(last.shapes).at(-1)).toBe('')
      const under = withTopic(shapes, named(shapes, 'A').id, false, ids('new'))!
      const made = under.shapes.find((shape) => shape.id === under.topic)!
      expect(made.y).toBeGreaterThan(named(under.shapes, 'A2').y)
      expect(overlaps(under.shapes)).toEqual([])

      // right of a topic under a main one it hangs from that topic; on a main topic, from it
      const a2 = named(shapes, 'A2')
      const right = { x: a2.x + a2.width + 50, y: mid(a2).y }
      expect(dropUnder(shapes, named(shapes, 'B1').id, right)).toBe(a2.id)
      expect(dropUnder(shapes, named(shapes, 'B1').id, mid(named(shapes, 'C')))).toBe(
        named(shapes, 'C').id,
      )
      // on a topic the one it hangs from takes it, whatever stands near
      const hung = mindMapOf(shapes, a2.id)!
      for (const text of ['A', 'B', 'C', 'A1', 'A2', 'A11', 'B1']) {
        const on = named(shapes, text)
        const main = hung.parent.get(on.id) === hung.root
        expect(dropUnder(shapes, named(shapes, 'D').id, mid(on))).toBe(
          main ? on.id : hung.parent.get(on.id),
        )
      }
      const moved = withDrop(shapes, named(shapes, 'B1').id, right)!
      expect(mindMapOf(moved, a2.id)!.children.get(a2.id)).toEqual([named(moved, 'B1').id])
      expect(overlaps(moved)).toEqual([])

      const go = (text: string, key: 'left' | 'right' | 'up' | 'down') => {
        const to = neighbour(shapes, named(shapes, text).id, key)
        return shapes.find((shape) => shape.id === to)?.text
      }
      expect(go('Plan', 'right')).toBe('A')
      expect(go('A', 'right')).toBe('B')
      expect(go('B', 'left')).toBe('A')
      expect(go('A', 'left')).toBe('Plan')
      expect(go('A1', 'right')).toBe('A11')
      expect(go('A11', 'left')).toBe('A1')
      expect(go('A1', 'down')).toBe('A2')
      expect(go('A2', 'up')).toBe('A1')
      // under a timeline's line, or back along the bone from its far end
      expect(go('B', structure === 'timeline' ? 'down' : 'up')).toBe('B1')
    }
  })

  it('moves the whole timeline or fishbone with its central topic', () => {
    const fish = put('fishbone')
    const all = branchWith(fish, named(fish, 'Plan').id)!
    expect(all.size).toBe(fish.length)
    expect(branchWith(map(), named(map(), 'Plan').id)).toBeUndefined()
  })

  it('draws a branch as its new place has it when a topic changes level', () => {
    for (const structure of ['timeline', 'fishbone'] as const) {
      const shapes = put(structure)
      // a main topic put under the one before it, and a new topic under a main one
      const down = withLevel(shapes, named(shapes, 'B').id, false)!
      expect(mindMapOf(down, named(down, 'B').id)!.parent.get(named(down, 'B').id)).toBe(
        named(down, 'A').id,
      )
      expect(lineTo(down, 'B').route === 'straight').toBe(structure === 'fishbone')
      expect(lineTo(down, 'B1').route).toBe('elbow')
      const added = withTopic(shapes, named(shapes, 'D').id, false, ids('new'))!
      const made = withTopic(added.shapes, added.topic, false, ids('more'))!
      const line = made.shapes.find(
        (shape): shape is ArrowShape => shape.type === 'arrow' && shape.to === made.topic,
      )!
      expect(line.route).toBe('elbow')
      expect(line.fromAt).toBeUndefined()
    }
  })
})
