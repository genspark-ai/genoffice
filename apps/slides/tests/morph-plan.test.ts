import { describe, expect, it } from 'vitest'
import type { RenderNode, RenderSlide } from '@genoffice/pptx-render'
import type { ShapeKey } from '../src/shared/ipc'
import {
  TURN_CAMERA,
  arrivingOpacity,
  collapseScale,
  flipTurn,
  morphEase,
  morphPlan,
  turnAngle,
  turnBetween,
  turnStrips,
  turnedCorners,
} from '../src/renderer/morph-plan'
import { wordPlan } from '../src/renderer/morph-text'

interface Spec {
  id: string
  spid: number
  name?: string
  x: number
  y: number
  w?: number
  h?: number
  rot?: number
  /** preset geometry; rect when left out */
  geo?: string
  fill?: string
  text?: string
  picture?: string
  children?: Spec[]
  decoration?: boolean
  textColor?: string
  flipH?: boolean
  flipV?: boolean
}

function node(s: Spec): RenderNode {
  const [w, h] = [s.w ?? 100, s.h ?? 50]
  const text = s.text && {
    lines: [
      {
        runs: [
          {
            text: s.text,
            x: 0,
            baselineY: 20,
            widthPx: s.text.length * 10,
            fontSizePx: 20,
            color: s.textColor ?? '#000000',
          },
        ],
        top: 0,
        height: 24,
      },
    ],
    insets: { l: 0, t: 0, r: 0, b: 0 },
  }
  return {
    id: s.id,
    sourceId: s.id,
    type: s.children ? 'group' : s.picture ? 'picture' : 'shape',
    box: {
      x: s.x,
      y: s.y,
      w,
      h,
      centerX: s.x + w / 2,
      centerY: s.y + h / 2,
      rotationDeg: s.rot ?? 0,
      flipH: !!s.flipH,
      flipV: !!s.flipV,
    },
    ...(s.children ? { children: s.children.map(node) } : {}),
    ...(s.picture ? { dataUrl: s.picture } : {}),
    ...(!s.children && !s.picture
      ? { presetGeometry: s.geo ?? 'rect', fill: { kind: 'solid', color: s.fill ?? '#4472C4' } }
      : {}),
    ...(s.decoration ? { decoration: true } : {}),
    ...(text ? { text } : {}),
  } as unknown as RenderNode
}

const slide = (...specs: Spec[]) => ({
  slide: { nodes: specs.map(node), widthPx: 1280, heightPx: 720 } as unknown as RenderSlide,
  keys: specs.map((s): ShapeKey => ({ sourceId: s.id, spid: s.spid, name: s.name ?? '' })),
})

const plan = (a: ReturnType<typeof slide>, b: ReturnType<typeof slide>, withText = true) =>
  morphPlan(a.slide, b.slide, a.keys, b.keys, withText)

const pairs = (p: ReturnType<typeof morphPlan>) =>
  Object.fromEntries([...p.fromOf].map(([to, f]) => [to, f.sourceId]))
const ids = (nodes: RenderNode[]) => nodes.map((n) => n.sourceId)

/** A group of a rectangle and an ellipse side by side, as the PowerPoint test decks have it */
const group = (id: string, x: number, y: number, more: Partial<Spec> = {}): Spec => ({
  id,
  spid: 39,
  name: 'G',
  x,
  y,
  w: 350,
  h: 100,
  children: [
    { id: `${id}-a`, spid: 30, name: 'A', x: 0, y: 0, w: 150, h: 100 },
    { id: `${id}-b`, spid: 31, name: 'B', x: 200, y: 0, w: 150, h: 100, geo: 'ellipse' },
  ],
  ...more,
})
const swapped = (id: string): Spec[] => [
  { id: `${id}-b`, spid: 31, name: 'B', x: 0, y: 0, w: 150, h: 100, geo: 'ellipse' },
  { id: `${id}-a`, spid: 30, name: 'A', x: 200, y: 0, w: 150, h: 100 },
]

describe('the turn a paired object makes', () => {
  it('goes the short way, whichever way the two angles are written', () => {
    expect(turnBetween(-90, 270)).toBe(0)
    expect(turnBetween(270, -90)).toBe(0)
    expect(turnBetween(350, 10)).toBe(20)
    expect(turnBetween(10, 350)).toBe(-20)
    expect(turnBetween(0, 90)).toBe(90)
    expect(turnBetween(30, -60)).toBe(-90)
  })

  // read off PowerPoint's movie of an arrow turned 0, 180, 0, 90, 270, 90: a half turn back retraces the one forward
  it('makes a half turn the way PowerPoint does, by where it starts', () => {
    expect(turnBetween(0, 180)).toBe(-180)
    expect(turnBetween(180, 0)).toBe(180)
    expect(turnBetween(90, 270)).toBe(180)
    expect(turnBetween(270, 90)).toBe(-180)
  })

  it('makes the same half turn however its angles are written', () => {
    expect(turnBetween(0, -180)).toBe(-180)
    expect(turnBetween(-180, 0)).toBe(180)
    expect(turnBetween(360, 180)).toBe(-180)
    expect(turnBetween(-270, 270)).toBe(180)
    expect(turnBetween(0, 180.0000001)).toBeCloseTo(-180, 5)
    expect(turnBetween(0, 179.9999999)).toBeCloseTo(-180, 5)
    expect(turnBetween(180.0000001, 0)).toBeCloseTo(180, 5)
    expect(turnBetween(179.9999999, 0)).toBeCloseTo(180, 5)
  })
})

describe('the pace of Morph', () => {
  it('moves a paired object as PowerPoint was measured to: fast first, then slowing', () => {
    // share of the duration → share of the way, read off the 2 s capture
    const measured: Array<[number, number]> = [
      [0.1, 0.077],
      [0.2, 0.244],
      [0.3, 0.432],
      [0.5, 0.744],
      [0.74, 0.944],
      [0.89, 0.991],
    ]
    for (const [t, way] of measured) expect(Math.abs(morphEase(t) - way)).toBeLessThan(0.02)
    expect([morphEase(0), morphEase(1)]).toEqual([0, 1])
  })

  it('brings an object with no partner in over the second half', () => {
    expect([0, 0.25, 0.5].map(arrivingOpacity)).toEqual([0, 0, 0])
    expect(arrivingOpacity(0.75)).toBeCloseTo(0.75)
    expect(arrivingOpacity(1)).toBe(1)
  })
})

describe('a pair flipped on one slide and not on the other', () => {
  const box = (flipH: boolean, flipV: boolean) =>
    node({ id: 'a', spid: 1, x: 0, y: 0, flipH, flipV }).box
  const turn = (q: number, entered: boolean) => ({
    axis: 'x' as const,
    angle: turnAngle(q, entered),
    eye: { x: 640, y: 360 },
    camera: TURN_CAMERA * 1280,
  })

  it('is turned about the axis of the flip that differs', () => {
    expect(flipTurn(box(false, false), box(true, false))).toBe('x')
    expect(flipTurn(box(true, true), box(true, false))).toBe('y')
    expect(flipTurn(box(false, true), box(true, false))).toBe('both')
    expect(flipTurn(box(true, false), box(true, false))).toBeNull()
  })

  it('flipped both ways shrinks to a point half way and grows back turned over', () => {
    // the new picture, drawn flipped both ways, starts as its own half turn: the old one
    expect(collapseScale(0, true)).toBe(-1)
    expect(collapseScale(0.25, true)).toBe(-0.5)
    expect(collapseScale(0.5, true)).toBe(0)
    expect(collapseScale(1, true)).toBe(1)
    expect([0, 0.5, 1].map((q) => collapseScale(q, false))).toEqual([1, 0, -1])
  })

  it('shrinks to an edge half way and opens out mirrored', () => {
    // the old picture as it is, then its back; the new one, drawn flipped, from its back
    expect(Math.cos(turnAngle(0, false))).toBeCloseTo(1)
    expect(Math.cos(turnAngle(0.25, false))).toBeCloseTo(Math.SQRT1_2)
    expect(Math.cos(turnAngle(0.5, false))).toBeCloseTo(0)
    expect(Math.cos(turnAngle(1, false))).toBeCloseTo(-1)
    expect(Math.cos(turnAngle(0, true))).toBeCloseTo(-1)
    expect(Math.cos(turnAngle(0.5, true))).toBeCloseTo(0)
    expect(Math.cos(turnAngle(0.75, true))).toBeCloseTo(Math.SQRT1_2)
    expect(Math.cos(turnAngle(1, true))).toBeCloseTo(1)
  })

  it('shows the card in the middle of the slide narrower and its near edge taller', () => {
    const at = (q: number) => turnedCorners({ x: 640, y: 360 }, 400, 200, 0, turn(q, false))
    const [tl, tr, br, bl] = at(0)
    expect([tl, tr, br, bl]).toEqual([
      { x: 440, y: 260 },
      { x: 840, y: 260 },
      { x: 840, y: 460 },
      { x: 440, y: 460 },
    ])
    const early = at(0.25)
    // the right edge comes towards us first
    expect(early[2]!.y - early[1]!.y).toBeGreaterThan(200)
    expect(early[3]!.y - early[0]!.y).toBeLessThan(200)
    expect(early[1]!.x - early[0]!.x).toBeLessThan(300)
    const half = at(0.5)
    expect(half[0]!.x).toBeCloseTo(640)
    expect(half[1]!.x).toBeCloseTo(640)
    expect(half[2]!.y - half[1]!.y).toBeGreaterThan(half[3]!.y - half[0]!.y)
    // at the end the corners have changed sides: mirrored
    const end = at(1)
    expect(end[0]!.x).toBeCloseTo(840)
    expect(end[1]!.x).toBeCloseTo(440)
    expect(end[1]!.y).toBeCloseTo(260)
  })

  it('turns about the other axis when the flip is the other one', () => {
    const half = turnedCorners({ x: 640, y: 360 }, 400, 200, 0, { ...turn(0.5, false), axis: 'y' })
    expect(half[0]!.y).toBeCloseTo(360)
    expect(half[3]!.y).toBeCloseTo(360)
    // the lower edge is the near one
    expect(half[2]!.x - half[3]!.x).toBeGreaterThan(half[1]!.x - half[0]!.x)
  })

  it('leans towards the middle of the slide when it is away from it', () => {
    const [tl, tr, br, bl] = turnedCorners({ x: 300, y: 200 }, 400, 200, 0, turn(0.4, false))
    // above the middle: the near edge reaches further up, both less far down
    expect(tr!.y).toBeLessThan(tl!.y)
    expect(Math.abs(br!.y - bl!.y)).toBeLessThan(Math.abs(tr!.y - tl!.y))
  })

  it('is drawn in strips across the turn, each at its own depth', () => {
    const strips = turnStrips(400, turn(0.25, false), 300)
    expect(strips[0]!.lo).toBe(-0.5)
    expect(strips.at(-1)!.hi).toBe(0.5)
    strips.slice(1).forEach((s, i) => {
      expect(s.lo).toBeCloseTo(strips[i]!.hi)
      expect(s.near).toBeGreaterThan(strips[i]!.near)
    })
    expect(strips[0]!.near).toBeLessThan(1)
    expect(strips.at(-1)!.near).toBeGreaterThan(1)
    // the new picture half a turn behind: the same edge of the frame is the near one, and
    // its strips still come the farthest first, so a nearer one is painted over a farther
    const behind = turnStrips(400, turn(0.25, true), 300)
    expect(Math.cos(turnAngle(0.25, true))).toBeLessThan(0)
    expect(behind[0]!.hi).toBe(0.5)
    expect(behind.at(-1)!.lo).toBe(-0.5)
    expect(behind.at(-1)!.near).toBeGreaterThan(1)
    behind.slice(1).forEach((s, i) => {
      expect(s.hi).toBeCloseTo(behind[i]!.lo)
      expect(s.near).toBeGreaterThan(behind[i]!.near)
    })
    // flat on: every strip as it is; further from the middle: more strips
    expect(turnStrips(400, turn(0, false), 300).every((s) => s.near === 1)).toBe(true)
    expect(turnStrips(100, turn(0.25, false), 300).length).toBeGreaterThan(
      turnStrips(100, turn(0.25, false), 150).length,
    )
  })

  it('pairs all the same', () => {
    const a = slide({ id: 'a', spid: 5, x: 0, y: 0, geo: 'rightArrow' })
    const b = slide({ id: 'b', spid: 5, x: 500, y: 300, geo: 'rightArrow', flipH: true })
    expect(pairs(plan(a, b))).toEqual({ b: 'a' })
  })
})

describe('what Morph pairs: objects that are alike', () => {
  it('pairs the same shape moved, resized, turned and recoloured', () => {
    const a = slide({ id: 'a', spid: 10, name: 'R', x: 100, y: 300, fill: '#0000FF' })
    const b = slide({
      id: 'b',
      spid: 10,
      name: 'R',
      x: 800,
      y: 200,
      w: 400,
      h: 300,
      rot: 30,
      fill: '#FF0000',
    })
    const p = plan(a, b)
    expect(pairs(p)).toEqual({ b: 'a' })
    expect(p.leaving).toEqual([])
    // the old colour stays under the new one coming over it
    expect([...p.blend]).toEqual([['b', 'over']])
    expect(plan(a, a).blend.size).toBe(0)
  })

  it('does not pair objects with the same id and name whose content differs', () => {
    const pic = (id: string, picture: string): Spec => ({
      id,
      spid: 12,
      name: 'Pic',
      x: 0,
      y: 0,
      picture,
    })
    const cases: Array<[Spec, Spec]> = [
      // a rectangle and an ellipse
      [
        { id: 'a', spid: 10, name: 'R', x: 100, y: 100 },
        { id: 'b', spid: 10, name: 'R', x: 800, y: 400, geo: 'ellipse' },
      ],
      // the same rectangle saying something else
      [
        { id: 'a', spid: 11, name: 'T', x: 100, y: 100, text: 'Alpha' },
        { id: 'b', spid: 11, name: 'T', x: 800, y: 400, text: 'Beta' },
      ],
      [pic('a', 'one.png'), pic('b', 'two.png')],
      // a group and a plain shape, either way
      [group('a', 100, 100), { id: 'b', spid: 39, name: 'G', x: 800, y: 500, w: 350, h: 100 }],
      [{ id: 'a', spid: 39, name: 'G', x: 100, y: 100, w: 350, h: 100 }, group('b', 800, 500)],
    ]
    for (const [from, to] of cases) {
      const p = plan(slide(from), slide(to))
      expect(pairs(p)).toEqual({})
      expect(ids(p.leaving)).toEqual(['a'])
    }
  })

  it('pairs shapes of the same geometry and no text whatever their ids, names and colours', () => {
    const k = (id: string): Spec => ({ id, spid: 52, name: 'K', x: 500, y: 550, w: 100, h: 100 })
    const a = slide(
      { id: 'u', spid: 50, name: 'U', x: 200, y: 200, w: 200, h: 200, fill: '#FF0000' },
      k('k1'),
    )
    const b = slide(
      { id: 'v', spid: 51, name: 'V', x: 800, y: 200, w: 200, h: 200, fill: '#0000FF' },
      k('k2'),
    )
    // the square that stayed keeps its own partner: the same id comes before the nearest
    expect(pairs(plan(a, b))).toEqual({ k2: 'k1', v: 'u' })
  })

  it('takes the same id first, then the same name, then the nearest', () => {
    const a = slide(
      { id: 'a1', spid: 2, name: 'One', x: 0, y: 0 },
      { id: 'a2', spid: 3, name: 'Two', x: 0, y: 200 },
      { id: 'a3', spid: 4, name: 'Three', x: 0, y: 400 },
      { id: 'a4', spid: 5, name: 'Four', x: 0, y: 600 },
    )
    const b = slide(
      { id: 'b1', spid: 9, name: 'Other', x: 900, y: 590 },
      { id: 'b2', spid: 8, name: 'Two', x: 900, y: 0 },
      { id: 'b3', spid: 2, name: 'Nine', x: 900, y: 400 },
      { id: 'b4', spid: 7, name: 'Else', x: 900, y: 300 },
    )
    expect(pairs(plan(a, b))).toEqual({ b3: 'a1', b2: 'a2', b1: 'a4', b4: 'a3' })
  })

  it('pairs two objects of the same !! name whatever they are', () => {
    const a = slide({ id: 'a', spid: 2, name: '!!Hero', x: 0, y: 0 })
    const b = slide({ id: 'b', spid: 7, name: '!!Hero', x: 500, y: 0, geo: 'ellipse', text: 'Hi' })
    expect(pairs(plan(a, b))).toEqual({ b: 'a' })
  })

  it('leaves the shapes of the master and layout out', () => {
    const a = slide({ id: 'a', spid: 5, x: 0, y: 300 })
    const b = slide(
      { id: 'deco', spid: 5, x: 0, y: 0, decoration: true },
      { id: 'b', spid: 6, x: 200, y: 300 },
    )
    expect(pairs(plan(a, b))).toEqual({ b: 'a' })
  })
})

describe('a shape with text painted otherwise than its partner', () => {
  it('keeps its old fill under the new one coming over it, whatever its text is set in', () => {
    const a = slide({ id: 'a', spid: 5, x: 0, y: 0, text: 'Morph', fill: '#1F4E79' })
    const filled = slide({ id: 'b', spid: 5, x: 500, y: 300, text: 'Morph', fill: '#FFC000' })
    expect([...plan(a, filled).blend]).toEqual([['b', 'over']])
    const lettered = slide({
      id: 'b',
      spid: 5,
      x: 500,
      y: 300,
      text: 'Morph',
      fill: '#1F4E79',
      textColor: '#C00000',
    })
    expect(pairs(plan(a, lettered))).toEqual({ b: 'a' })
    expect([...plan(a, lettered).blend]).toEqual([])
  })
})

describe('what Morph pairs: a group is one object', () => {
  it('moves a group as one object when it was moved, turned or resized', () => {
    const a = slide(group('ga', 100, 100))
    for (const to of [
      group('gb', 800, 500),
      group('gb', 800, 400, { rot: 45 }),
      group('gb', 800, 400, {
        w: 700,
        h: 200,
        children: [
          { id: 'gb-a', spid: 30, x: 0, y: 0, w: 300, h: 200 },
          { id: 'gb-b', spid: 31, x: 400, y: 0, w: 300, h: 200, geo: 'ellipse' },
        ],
      }),
    ]) {
      const p = plan(a, slide(to))
      expect(pairs(p)).toEqual({ gb: 'ga' })
      expect(p.blend.size).toBe(0)
    }
  })

  it('moves a group one member of which was recoloured as one object, its picture fading into the new one', () => {
    const to = group('gb', 800, 500)
    to.children![1]!.fill = '#7030A0'
    const p = plan(slide(group('ga', 100, 100)), slide(to))
    expect(pairs(p)).toEqual({ gb: 'ga' })
    expect([...p.blend]).toEqual([['gb', 'fade']])
  })

  it('moves a nested group as one object', () => {
    const nested = (id: string, x: number, y: number): Spec => ({
      id,
      spid: 39,
      name: 'G',
      x,
      y,
      w: 500,
      h: 100,
      children: [
        { ...group(`${id}-h`, 0, 0), spid: 38, name: 'H' },
        { id: `${id}-c`, spid: 32, name: 'C', x: 400, y: 0, w: 100, h: 100, geo: 'triangle' },
      ],
    })
    const p = plan(slide(nested('ga', 100, 100)), slide(nested('gb', 700, 500)))
    expect(pairs(p)).toEqual({ gb: 'ga' })
    expect(p.blend.size).toBe(0)
  })

  it('pairs a group changed where it is: a member moved and widened, members swapped', () => {
    const a = slide(group('ga', 100, 100))
    const widened = group('gb', 100, 100, {
      h: 300,
      children: [
        { id: 'gb-a', spid: 30, x: 0, y: 0, w: 150, h: 100 },
        { id: 'gb-b', spid: 31, x: 150, y: 200, w: 200, h: 100, geo: 'ellipse', fill: '#ED7D31' },
      ],
    })
    for (const to of [widened, group('gb', 100, 100, { children: swapped('gb') })]) {
      const p = plan(a, slide(to))
      expect(pairs(p)).toEqual({ gb: 'ga' })
      expect([...p.blend]).toEqual([['gb', 'fade']])
    }
  })

  it('does not pair a group that was moved and rearranged, unless its name starts with !!', () => {
    const a = group('ga', 100, 100)
    const b = group('gb', 800, 500, { children: swapped('gb') })
    const p = plan(slide(a), slide(b))
    expect(pairs(p)).toEqual({})
    expect(ids(p.leaving)).toEqual(['ga'])

    const named = plan(slide({ ...a, name: '!!G' }), slide({ ...b, name: '!!G' }))
    expect(pairs(named)).toEqual({ gb: 'ga' })
    expect([...named.blend]).toEqual([['gb', 'fade']])
  })

  it('never pairs a member with a member or with an ungrouped shape', () => {
    const loose = slide(
      { id: 'la', spid: 30, name: '!!A', x: 200, y: 500, w: 150, h: 100 },
      { id: 'lb', spid: 31, name: '!!B', x: 1000, y: 200, w: 150, h: 100, geo: 'ellipse' },
    )
    const grouped = group('g', 100, 100)
    grouped.children![0]!.name = '!!A'
    grouped.children![1]!.name = '!!B'
    expect(pairs(plan(slide(grouped), loose))).toEqual({})
    expect(pairs(plan(loose, slide({ ...grouped, x: 700, y: 300, rot: 45 })))).toEqual({})
  })

  it('does not pair a moved group whose member says something else, whatever the option', () => {
    const worded = (id: string, x: number, text: string): Spec => {
      const g = group(id, x, 100)
      g.children![0]!.text = text
      return g
    }
    const a = slide(worded('ga', 100, 'go go stop'))
    const b = slide(worded('gb', 800, 'stop go go'))
    expect(pairs(plan(a, b))).toEqual({})
    expect(pairs(plan(a, b, false))).toEqual({})
    // the same words: one object, and nothing of it is cut
    const same = slide(worded('gb', 800, 'go go stop'))
    const p = plan(a, same, false)
    expect(pairs(p)).toEqual({ gb: 'ga' })
    expect(wordPlan(a.slide.nodes, same.slide.nodes, p.fromOf, 'word')).toBeNull()
  })
})

describe('what Morph pairs when it cuts text', () => {
  it('pairs two shapes that say different things, so their words can travel', () => {
    const a = slide({ id: 'a', spid: 21, name: 'W', x: 100, y: 100, w: 400, text: 'go go stop' })
    const b = slide({ id: 'b', spid: 21, name: 'W', x: 200, y: 400, w: 400, text: 'stop go go go' })
    expect(pairs(plan(a, b))).toEqual({})
    const p = plan(a, b, false)
    expect(pairs(p)).toEqual({ b: 'a' })
    const cut = wordPlan(a.slide.nodes, b.slide.nodes, p.fromOf, 'word')!.to.get(b.slide.nodes[0]!)!
    expect(cut.from.map((x) => x?.piece.key ?? null)).toEqual(['stop', 'go', 'go', null])
  })
})
