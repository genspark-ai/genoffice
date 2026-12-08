import { describe, expect, it } from 'vitest'
import {
  BOOK_DOWN,
  CRANE_FINE,
  CRANE_BANK_DIM,
  CRANE_DIM,
  CRANE_FOLD,
  CRANE_GONE,
  LEAF_SPAN,
  MESH_KINDS,
  VORTEX_GRID,
  VORTEX_TIMES,
  bands,
  bookLeaf,
  bookTurn,
  crane,
  curl,
  dart,
  dartBody,
  drawMesh,
  fold,
  grid,
  leaf,
  paintMesh,
  rnd,
  vortexFrame,
  type Mesh,
  type MeshKind,
  type VortexFrame,
  type VortexPiece,
} from '../src/renderer/video-export/mesh-transitions'
import { drawTransition } from '../src/renderer/video-export/transitions'
import { transitionVariantsOf } from '../src/renderer/transition-options'

const W = 320
const H = 180

type Call = [name: string, ...args: unknown[]]
const GRADIENT = { addColorStop() {} }

/** a context that records every call and every style set; patterns and gradients are named tokens */
function recorder() {
  const calls: Call[] = []
  const ctx = new Proxy(
    {},
    {
      get: (_t, name) => {
        if (name === 'canvas') return undefined
        return (...args: unknown[]) => {
          calls.push([String(name), ...args])
          if (name === 'createPattern') return `pattern:${String(args[0])}`
          if (name === 'createLinearGradient' || name === 'createRadialGradient') return GRADIENT
          return undefined
        }
      },
      set: (_t, name, value) => {
        calls.push([`${String(name)}=`, value])
        return true
      },
    },
  )
  return { ctx: ctx as unknown as CanvasRenderingContext2D, calls }
}

const frame = (kind: MeshKind, variant: string | null, u: number): Call[] => {
  const { ctx, calls } = recorder()
  drawTransition(ctx, 'prev' as never, 'next' as never, kind, u, W, H, variant as never)
  return calls
}
const named = (calls: Call[], name: string) => calls.filter((c) => c[0] === name)
/** x of every corner laid on the canvas, sorted */
const cornersX = (calls: Call[]) =>
  calls
    .filter((c) => c[0] === 'moveTo' || c[0] === 'lineTo')
    .map((c) => c[1] as number)
    .sort((a, b) => a - b)
const area = (m: Mesh) =>
  m.tris.reduce(
    (sum, t) =>
      sum +
      Math.abs((t.b.sx - t.a.sx) * (t.c.sy - t.a.sy) - (t.c.sx - t.a.sx) * (t.b.sy - t.a.sy)) / 2,
    0,
  )

const all = MESH_KINDS.flatMap((kind) => {
  const variants = transitionVariantsOf(kind)
  return (variants.length ? variants : [null]).map((v) => [kind, v] as const)
})

describe('the simulated transitions', () => {
  it('are the fifteen PowerPoint plays with paper, cloth, shards and pieces', () => {
    expect([...MESH_KINDS].sort()).toEqual(
      [
        'airplane',
        'crush',
        'curtains',
        'drape',
        'fracture',
        'glitter',
        'honeycomb',
        'origami',
        'pageCurl',
        'peelOff',
        'prestige',
        'ripple',
        'shred',
        'vortex',
        'wind',
      ].sort(),
    )
    expect(all).toHaveLength(40)
  })

  it.each(all)('%s %s is the page left at the start and the page entered at the end', (kind, v) => {
    for (const [u, page] of [
      [0, 'prev'],
      [-0.2, 'prev'],
      [1, 'next'],
      [1.3, 'next'],
    ] as const) {
      const calls = frame(kind, v, u)
      expect(named(calls, 'drawImage')).toEqual([['drawImage', page, 0, 0]])
      expect(named(calls, 'fill')).toEqual([])
      expect(named(calls, 'fillRect')).toEqual([])
    }
  })

  it.each(all)('%s %s draws the same frame from the same progress', (kind, v) => {
    for (const u of [0.07, 0.31, 0.5, 0.77, 0.96]) {
      const calls = frame(kind, v, u)
      expect(calls.length).toBeGreaterThanOrEqual(4)
      expect(calls).toEqual(frame(kind, v, u))
      for (const c of calls)
        for (const a of c.slice(1)) if (typeof a === 'number') expect(Number.isFinite(a)).toBe(true)
    }
  })

  it('goes through drawTransition, which plays the first Effect Option when the slide sets none', () => {
    for (const kind of MESH_KINDS) {
      const { ctx, calls } = recorder()
      drawMesh(
        ctx,
        'prev' as never,
        'next' as never,
        kind,
        transitionVariantsOf(kind)[0] ?? null,
        0.4,
        W,
        H,
      )
      expect(frame(kind, null, 0.4)).toEqual(calls)
    }
  })

  it.each([
    ['pageCurl', 'singleLeft', 'singleRight'],
    ['pageCurl', 'doubleLeft', 'doubleRight'],
    ['peelOff', 'left', 'right'],
    ['drape', 'left', 'right'],
    ['wind', 'right', 'left'],
    ['origami', 'right', 'left'],
    ['airplane', 'right', 'left'],
  ] as const)('%s %s and %s are mirror images', (kind, one, other) => {
    for (const u of [0.45, 0.6]) {
      const a = cornersX(frame(kind, one, u))
      const b = cornersX(frame(kind, other, u))
        .map((x) => W - x)
        .sort((p, q) => p - q)
      expect(a.length).toBeGreaterThan(10)
      expect(b).toHaveLength(a.length)
      a.forEach((x, i) => expect(Math.abs(x - b[i]!)).toBeLessThan(1e-6))
      expect(a).not.toEqual(cornersX(frame(kind, other, u)))
    }
  })

  it('Shred cuts the page left up on a black stage, then closes the page entered up', () => {
    for (const v of ['stripsIn', 'stripsOut', 'particlesIn', 'particlesOut']) {
      for (const [u, page] of [
        [0.3, 'prev'],
        [0.8, 'next'],
      ] as const) {
        const calls = frame('shred', v, u)
        expect(named(calls, 'drawImage')).toEqual([])
        expect(named(calls, 'fillRect')).toEqual([['fillRect', 0, 0, W, H]])
        expect(named(calls, 'createPattern')).toEqual([['createPattern', page, 'no-repeat']])
      }
    }
    // thirty strips of three cuts against twenty-four by fourteen pieces
    expect(named(frame('shred', 'stripsIn', 0.02), 'beginPath')).toHaveLength(180)
    expect(named(frame('shred', 'particlesOut', 0.02), 'beginPath')).toHaveLength(672)
    // In swaps the pages far off, Out past the viewer: the last of the page left is small or large
    const width = (v: string) => {
      const xs = cornersX(frame('shred', v, 0.6))
      return xs[xs.length - 1]! - xs[0]!
    }
    expect(width('stripsIn')).toBeLessThan(W * 0.5)
    expect(width('stripsOut')).toBeGreaterThan(W * 1.5)
  })

  it('Drape leaves the page left alone at first, then lets the page entered fall over it', () => {
    for (const v of ['left', 'right']) {
      expect(frame('drape', v, 0.25)).toEqual(frame('drape', v, 0.05))
      expect(named(frame('drape', v, 0.25), 'createPattern')).toEqual([])
      const calls = frame('drape', v, 0.5)
      expect(named(calls, 'drawImage')).toEqual([['drawImage', 'prev', 0, 0]])
      expect(named(calls, 'createPattern')).toEqual([['createPattern', 'next', 'no-repeat']])
    }
  })

  it('Prestige holds the page left flat, then whisks it off by the top', () => {
    for (const t of named(frame('prestige', null, 0.35), 'transform'))
      [1, 0, 0, 1, 0, 0].forEach((v, i) => expect(t[i + 1] as number).toBeCloseTo(v, 9))
    const ys = (u: number) =>
      frame('prestige', null, u)
        .filter((c) => c[0] === 'moveTo' || c[0] === 'lineTo')
        .map((c) => c[2] as number)
    expect(Math.min(...ys(0.35))).toBeGreaterThan(-2)
    expect(Math.min(...ys(0.75))).toBeLessThan(-H * 0.3)
    expect(Math.max(...ys(0.93))).toBeLessThan(H * 0.5)
  })

  it('Fracture cracks from one point to the edges before a shard falls', () => {
    const calls = frame('fracture', null, 0.05)
    // eighteen wedges, each a tip and two pieces further out
    expect(named(calls, 'beginPath')).toHaveLength(18 * 5)
    for (const t of named(calls, 'transform'))
      [1, 0, 0, 1, 0, 0].forEach((v, i) => expect(t[i + 1] as number).toBeCloseTo(v, 9))
    const starts = named(calls, 'moveTo')
    const tips = starts.filter(
      (c) => Math.hypot((c[1] as number) - 0.52 * W, (c[2] as number) - 0.47 * H) < 2,
    )
    expect(tips.length).toBeGreaterThanOrEqual(18)
    const lowest = (u: number) =>
      Math.min(
        ...frame('fracture', null, u)
          .filter((c) => c[0] === 'moveTo' || c[0] === 'lineTo')
          .map((c) => c[2] as number),
      )
    expect(lowest(0.25)).toBeLessThan(H * 0.1)
    expect(lowest(0.9)).toBeGreaterThan(H * 0.5)
  })

  it('Curtains lay nothing over the page entered', () => {
    expect(named(frame('curtains', null, 0.2), 'fillRect')).toEqual([])
  })

  it('Page Curl Single lies still, then the whole page is drawn off over the side named', () => {
    for (const v of ['singleLeft', 'singleRight']) {
      for (const [u, page] of [
        [LEAF_SPAN[0] - 0.01, 'prev'],
        [LEAF_SPAN[1] + 0.01, 'next'],
      ] as const) {
        const calls = frame('pageCurl', v, u)
        expect(named(calls, 'drawImage')).toEqual([['drawImage', page, 0, 0]])
        expect(named(calls, 'createPattern')).toEqual([])
      }
      // the climb is sixteen columns of three cells at most; the flat rest is the page moved along
      const calls = frame('pageCurl', v, 0.4)
      expect(named(calls, 'beginPath').length).toBeGreaterThan(20)
      expect(named(calls, 'beginPath').length).toBeLessThanOrEqual(16 * 3 * 2 + 1)
      const slid = (named(calls, 'drawImage')[1]![2] as number) * (v === 'singleLeft' ? -1 : 1)
      expect(slid).toBeGreaterThan(W * 0.05)
      expect(slid).toBeLessThan(W * 0.15)
    }
    // the edge that trails is the right one for Left: the page entered shows from the right
    const trailing = (u: number) => {
      const calls = frame('pageCurl', 'singleLeft', u)
      const flat = named(calls, 'rect').map((c) => (c[1] as number) + (c[3] as number))
      return Math.max(...flat, ...cornersX(calls).filter((x) => Math.abs(x) < 1e6))
    }
    expect(trailing(0.3)).toBeGreaterThan(W * 0.97)
    expect(trailing(0.5)).toBeLessThan(W * 0.8)
    expect(trailing(0.5)).toBeGreaterThan(W * 0.6)
    expect(trailing(0.65)).toBeLessThan(W * 0.4)
    expect(named(frame('pageCurl', 'singleLeft', 0.74), 'fill')).toEqual([])
    const leading = cornersX(frame('pageCurl', 'singleRight', 0.5))
    expect(leading[leading.length - 1]!).toBeGreaterThan(W)
  })

  it('Airplane cuts the page to a dart with its nose up, holds it, then throws it up and away', () => {
    for (const v of ['right', 'left']) {
      // the body's 120 faces, and two more for each side piece until it has slid off
      expect(named(frame('airplane', v, 0.1), 'beginPath')).toHaveLength(124)
      expect(named(frame('airplane', v, 0.6), 'beginPath')).toHaveLength(120)
      const ys = (u: number) =>
        frame('airplane', v, u)
          .filter((c) => c[0] === 'moveTo' || c[0] === 'lineTo')
          .map((c) => c[2] as number)
      expect(Math.max(...ys(0.925))).toBeLessThan(0)
      expect(named(frame('airplane', v, 0.94), 'createPattern')).toEqual([])
    }
    const early = cornersX(frame('airplane', 'right', 0.2))
    expect(early[0]!).toBeLessThan(-W * 0.2)
    expect(early[early.length - 1]!).toBeGreaterThan(W * 1.2)
  })

  it('Page Curl Double lifts the half named at once, carries it over the middle and has it down by four fifths', () => {
    for (const [v, side] of [
      ['doubleLeft', 1],
      ['doubleRight', -1],
    ] as const) {
      // the leaf's corners, from the middle of the page toward the side it starts on
      const reach = (u: number) =>
        cornersX(frame('pageCurl', v, u))
          .filter((x) => Math.abs(x) < 1e6)
          .map((x) => side * (x - W / 2))
      // the half that stays is one clipped rectangle; the leaf is the paths after it
      const leaf = (u: number) => reach(u).filter((x) => Math.abs(x + W / 2) > 1e-6)
      expect(Math.max(...leaf(0.15))).toBeGreaterThan(W * 0.3)
      expect(Math.min(...leaf(0.15).filter((x) => x > -W * 0.49))).toBeGreaterThan(-2)
      expect(Math.min(...leaf(0.65))).toBeLessThan(-W * 0.25)
      expect(Math.max(...leaf(0.7))).toBeLessThan(W * 0.05)
      const down = frame('pageCurl', v, BOOK_DOWN + 0.01)
      expect(named(down, 'drawImage')).toEqual([['drawImage', 'next', 0, 0]])
      expect(named(down, 'createPattern')).toEqual([])
    }
  })

  it('Origami folds the page where it lies: strips back, a pinched waist bent smoothly, then the crane', () => {
    const TAIL = 6
    const HEAD = 4
    const FAR_WING = 3
    for (const [w, h] of [
      [320, 180],
      [180, 320],
    ] as const) {
      const at = (u: number, flip = false) => crane(u, w, h, flip)
      const still = at(CRANE_FOLD[0] - 0.01)
      expect(still.tris).toHaveLength(18)
      expect(area(still)).toBeCloseTo(w * h, 6)
      for (const p of still.v) {
        expect(p.x).toBeCloseTo(p.sx, 9)
        expect(p.y).toBeCloseTo(p.sy, 9)
        expect(p.z).toBe(0)
      }
      // the strips turn about their creases, slowly at first: each keeps its width on the way
      const turning = at((CRANE_FOLD[0] + CRANE_FOLD[1]) / 2)
      const strip = (m: Mesh) =>
        Math.hypot(m.v[3]!.x - m.v[9]!.x, m.v[3]!.y - m.v[9]!.y, m.v[3]!.z - m.v[9]!.z)
      expect(strip(turning)).toBeCloseTo(w * 0.17, 6)
      expect(turning.v[3]!.x - turning.v[9]!.x).toBeGreaterThan(w * 0.165)
      // the side strips are turned back, away from the viewer, inside the page's edges
      const tucked = at(CRANE_FOLD[1])
      expect(strip(tucked)).toBeCloseTo(w * 0.17, 6)
      const knots = tucked.v.slice(0, 16)
      expect(
        knots
          .filter((p) => p.z < knots[0]!.z - 1e-9)
          .map((p) => p.sx)
          .sort(),
      ).toEqual([0, 0, 0, w, w, w])
      expect(Math.min(...knots.map((p) => p.x))).toBeGreaterThan(w * 0.1)
      expect(Math.max(...knots.map((p) => p.x))).toBeLessThan(w * 0.9)
      // while it folds every face is cut fine and the whole page is still there
      expect(tucked.tris).toHaveLength(18 * CRANE_FINE ** 2)
      expect(area(tucked)).toBeCloseTo(w * h, 6)
      // the waist is narrower than the top and the bottom
      const pinched = at(CRANE_FOLD[2])
      const width = (i: number, j: number) => pinched.v[j]!.x - pinched.v[i]!.x
      expect(width(7, 8)).toBeLessThan(width(3, 4) * 0.9)
      expect(width(7, 8)).toBeLessThan(width(6, 5) * 0.7)
      // and the top edge is a curve through its three knots, not two straight runs
      const along = (list: typeof pinched.v) => {
        const heading = list.slice(1).map((p, i) => Math.atan2(p.y - list[i]!.y, p.x - list[i]!.x))
        return Math.max(...heading.slice(1).map((a, i) => Math.abs(a - heading[i]!)))
      }
      const edge = pinched.v
        .filter((p) => p.sy === 0 && p.sx >= w * 0.17 && p.sx <= w * 0.83)
        .sort((p, q) => p.sx - q.sx)
        .filter((p, i, list) => !i || p.sx - list[i - 1]!.sx > 1e-6)
      expect(edge).toHaveLength(2 * CRANE_FINE + 1)
      expect(along(edge)).toBeLessThan(along([3, 1, 4].map((i) => pinched.v[i]!)) * 0.65)
      // the bird is the same fold on a wide and a tall page: tail low on the left, head high on
      // the right, the far wing's tip above both
      const bird = at(0.25)
      expect(bird.tris).toHaveLength(18)
      const part = (m: Mesh, i: number) => [m.v[i]!.x / w, m.v[i]!.y / h]
      expect(part(bird, TAIL)[0]).toBeCloseTo(0.17, 1)
      expect(part(bird, TAIL)[1]).toBeCloseTo(0.71, 1)
      expect(part(bird, HEAD)[0]).toBeCloseTo(0.86, 1)
      expect(part(bird, HEAD)[1]).toBeCloseTo(0.36, 1)
      expect(part(bird, FAR_WING)[1]).toBeLessThan(0.22)
      const left = at(0.25, true)
      expect(part(left, TAIL)[0]).toBeCloseTo(1 - part(bird, TAIL)[0]!, 9)
      expect(part(left, HEAD)[1]).toBeCloseTo(part(bird, HEAD)[1]!, 9)
      // tail and far wing are flat faces near their size on the page
      const lies = (t: Mesh['tris'][number]) =>
        Math.abs((t.b.x - t.a.x) * (t.c.y - t.a.y) - (t.c.x - t.a.x) * (t.b.y - t.a.y)) /
        Math.abs((t.b.sx - t.a.sx) * (t.c.sy - t.a.sy) - (t.c.sx - t.a.sx) * (t.b.sy - t.a.sy))
      const face = (...at: number[]) =>
        bird.tris.find((t) => [t.a, t.b, t.c].every((p) => at.includes(bird.v.indexOf(p))))!
      expect(lies(face(0, 2, 6))).toBeGreaterThan(0.6)
      expect(lies(face(3, 1, 7))).toBeGreaterThan(0.7)
      // layered as folded: far wing under the tail, the tail under the near wing, the strip over it
      const rank = (...at: number[]) => face(...at).rank!
      expect(rank(3, 1, 7)).toBeLessThan(rank(0, 2, 6))
      expect(rank(0, 2, 6)).toBeLessThan(rank(0, 8, 2))
      expect(rank(0, 8, 2)).toBeLessThan(rank(8, 11, 5))
      // that strip shows its underside: it lies the other way round than on the page
      const way = (t: Mesh['tris'][number], on: 'page' | 'now') => {
        const [ax, ay, bx, by, cx, cy] =
          on === 'page'
            ? [t.a.sx, t.a.sy, t.b.sx, t.b.sy, t.c.sx, t.c.sy]
            : [t.a.x, t.a.y, t.b.x, t.b.y, t.c.x, t.c.y]
        return Math.sign((bx - ax) * (cy - ay) - (cx - ax) * (by - ay))
      }
      expect(way(face(8, 11, 5), 'now')).toBe(-way(face(8, 11, 5), 'page'))
      expect(way(face(0, 2, 6), 'now')).toBe(way(face(0, 2, 6), 'page'))
    }
  })

  it('Origami hovers beating its wings, then banks and flies off over the top corner on the side named', () => {
    const TAIL = 6
    const HEAD = 4
    const middle = (u: number, flip: boolean) => {
      const m = crane(u, W, H, flip)
      return [(m.v[TAIL]!.x + m.v[HEAD]!.x) / 2 / W, (m.v[TAIL]!.y + m.v[HEAD]!.y) / 2 / H]
    }
    for (const [flip, to] of [
      [false, 1],
      [true, -1],
    ] as const) {
      const across = (u: number) => 0.5 + to * (middle(u, flip)[0]! - 0.5)
      for (const u of [0.15, 0.3, 0.4]) {
        expect(across(u)).toBeGreaterThan(0.45)
        expect(across(u)).toBeLessThan(0.58)
        expect(middle(u, flip)[1]).toBeGreaterThan(0.48)
        expect(middle(u, flip)[1]).toBeLessThan(0.6)
      }
      expect(across(0.6)).toBeGreaterThan(0.7)
      expect(across(0.78)).toBeGreaterThan(0.9)
      expect(middle(0.78, flip)[1]).toBeLessThan(0.3)
      // smaller as it goes
      const reach = (u: number) =>
        Math.abs(crane(u, W, H, flip).v[HEAD]!.x - crane(u, W, H, flip).v[TAIL]!.x)
      expect(reach(0.84)).toBeLessThan(reach(0.3) * 0.55)
      // it climbs as it banks away: the line from tail to head is steeper
      const pitch = (u: number) => {
        const m = crane(u, W, H, flip)
        return (m.v[TAIL]!.y - m.v[HEAD]!.y) / Math.abs(m.v[HEAD]!.x - m.v[TAIL]!.x)
      }
      expect(pitch(0.7)).toBeGreaterThan(pitch(0.3) + 0.15)
      const variant = flip ? 'left' : 'right'
      expect(named(frame('origami', variant, 0.5), 'createPattern')).toHaveLength(1)
      const gone = frame('origami', variant, CRANE_GONE)
      expect(named(gone, 'drawImage')).toEqual([['drawImage', 'next', 0, 0]])
      expect(named(gone, 'createPattern')).toEqual([])
    }
    // the near wing swings down a third of the page and stays down; the far wing comes down and goes up again
    const tip = (u: number, i: number) => (crane(u, W, H).v[i]!.y - crane(u, W, H).v[TAIL]!.y) / H
    expect(tip(0.5, 5) - tip(0.2, 5)).toBeGreaterThan(0.24)
    expect(tip(0.5, 3) - tip(0.2, 3)).toBeGreaterThan(0.2)
    expect(tip(0.4, 3)).toBeLessThan(tip(0.35, 3) - 0.08)
    // on the far wing's down stroke the bird pitches: its tail reaches further back, then returns
    const tail = (u: number) => crane(u, W, H).v[TAIL]!.x / W
    expect(tail(0.35)).toBeLessThan(tail(0.3) - 0.02)
    expect(tail(0.4)).toBeCloseTo(tail(0.3), 2)
  })

  it('a face with a rank is painted after every face of a lower rank, however near that one is', () => {
    const far = grid([0, W / 2], [0, H]).tris[0]!
    const near = grid([W / 2, W], [0, H]).tris[0]!
    for (const p of [near.a, near.b, near.c]) p.z = 20
    const v = [far.a, far.b, far.c, near.a, near.b, near.c]
    const starts = (tris: Mesh['tris']) => {
      const { ctx, calls } = recorder()
      paintMesh(ctx, 'prev' as never, { v, tris }, W, H)
      return named(calls, 'moveTo').map((c) => (c[1] as number) > W / 4)
    }
    expect(starts([near, far])).toEqual([false, true])
    expect(
      starts([
        { ...near, rank: 0 },
        { ...far, rank: 1 },
      ]),
    ).toEqual([true, false])
  })

  it('Ripple spreads from the middle or from the corner named', () => {
    const centre = (v: string) => {
      const arc = named(frame('ripple', v, 0.5), 'arc')[0]!
      return [arc[1], arc[2]]
    }
    expect(centre('center')).toEqual([W / 2, H / 2])
    expect(centre('fromTopLeft')).toEqual([0, 0])
    expect(centre('fromTopRight')).toEqual([W, 0])
    expect(centre('fromBottomLeft')).toEqual([0, H])
    expect(centre('fromBottomRight')).toEqual([W, H])
  })

  it('Origami springs from the pinch into the crane and settles, a shade darker than the page', () => {
    const HEAD = 4
    const x = (u: number) => crane(u, W, H).v[HEAD]!.x
    const done = (u: number) => (x(u) - x(CRANE_FOLD[2])) / (x(0.2) - x(CRANE_FOLD[2]))
    expect(CRANE_FOLD[3]).toBeCloseTo(0.17, 6)
    expect(done(0.11)).toBeGreaterThan(0.25)
    expect(done(0.11)).toBeLessThan(0.45)
    expect(done(0.13)).toBeGreaterThan(0.55)
    expect(done(0.13)).toBeLessThan(0.75)
    expect(done(0.16)).toBeGreaterThan(0.9)
    // the black laid over each face: none on the flat page, at least the bird's own shade later
    const shades = (u: number) => {
      const calls = frame('origami', 'right', u)
      return calls.flatMap((c, i) =>
        c[0] === 'fillStyle=' && c[1] === '#000' ? [calls[i - 1]![1] as number] : [],
      )
    }
    expect(shades(CRANE_FOLD[0] - 0.01)).toEqual([])
    for (const u of [0.2, 0.5, 0.7]) {
      const got = shades(u)
      expect(got.length).toBeGreaterThanOrEqual(15)
      expect(Math.min(...got)).toBeGreaterThan(CRANE_DIM * 0.5)
      expect(got.reduce((s, n) => s + n, 0) / got.length).toBeLessThan(CRANE_DIM + 0.12)
    }
    // banked toward the lamp it is shaded that much more, so it flies as dark as it hovered
    const mean = (u: number) => shades(u).reduce((t, n) => t + n, 0) / shades(u).length
    expect(Math.abs(mean(0.7) - mean(0.2))).toBeLessThan(0.03)
    expect(Math.min(...shades(0.7))).toBeGreaterThan(Math.min(...shades(0.2)) + CRANE_BANK_DIM / 2)
  })

  it('Vortex cuts every page into the same small pieces and draws each as its own cell', () => {
    for (const [w, h] of [
      [320, 180],
      [180, 320],
    ] as const) {
      const f = vortexFrame('fromLeft', 0.2, w, h)
      expect([f.cols, f.rows]).toEqual([VORTEX_GRID.cols, VORTEX_GRID.rows])
      expect(f.flying.length).toBeGreaterThan(f.cols * f.rows * 0.55)
      expect(f.flying.length).toBeLessThanOrEqual(f.cols * f.rows)
      const { ctx, calls } = recorder()
      drawMesh(ctx, 'prev' as never, 'next' as never, 'vortex', 'fromLeft', 0.2, w, h)
      const drawn = named(calls, 'drawImage').filter((c) => c.length === 10)
      expect(drawn.length).toBeGreaterThan(f.flying.length * 0.6)
      for (const c of drawn) {
        expect(c[1]).toBe('prev')
        expect(c[4] as number).toBeCloseTo(w / f.cols, 6)
        expect(c[5] as number).toBeCloseTo(h / f.rows, 6)
      }
    }
  })

  it('Vortex breaks the page left up from the side named, and settles the page entered there last', () => {
    const T = VORTEX_TIMES
    const sides = [
      ['fromLeft', 0, 1],
      ['fromRight', 0, -1],
      ['fromTop', 1, 1],
      ['fromBottom', 1, -1],
    ] as const
    for (const [v, axis, sign] of sides) {
      const n = axis ? VORTEX_GRID.rows : VORTEX_GRID.cols
      // how far from the side named the cells still in place begin and end, 0..1
      const reach = (runs: Array<[number, number, number]>) => {
        const at = runs.flatMap(([r, from, to]) => (axis ? [r, r + 1] : [from, to]))
        const lo = Math.min(...at) / n
        const hi = Math.max(...at) / n
        return sign > 0 ? [lo, hi] : [1 - hi, 1 - lo]
      }
      const early = vortexFrame(v, T.sweep * 0.4, W, H)
      expect(early.home.entering).toEqual([])
      const [from, to] = reach(early.home.leaving)
      expect(from).toBeGreaterThan(0.25)
      expect(from).toBeLessThan(0.5)
      expect(to).toBe(1)
      // the pieces in the air are those on the side named
      const mean = (f: VortexFrame) =>
        f.flying.reduce((s, p) => s + (axis ? p.r / f.rows : p.c / f.cols), 0) / f.flying.length
      expect(sign > 0 ? mean(early) : 1 - mean(early)).toBeLessThan(0.3)

      const late = vortexFrame(v, T.land + (T.landed - T.land) * 0.6, W, H)
      expect(late.home.leaving).toEqual([])
      const [back, end] = reach(late.home.entering)
      expect(back).toBeGreaterThan(0.3)
      expect(back).toBeLessThan(0.5)
      expect(end).toBe(1)
      expect(late.flying.every((p) => !p.leaving)).toBe(true)
      // every piece of the page entered not yet down is in the air, solid: none is held back to
      // pop in (a few of the nearest are still outside the picture)
      const down = late.home.entering.reduce((n, [, from, to]) => n + to - from, 0)
      expect(late.flying.length + down).toBeGreaterThan(VORTEX_GRID.cols * VORTEX_GRID.rows * 0.95)
      expect(late.flying.every((p) => p.alpha === 1)).toBe(true)
      expect(sign > 0 ? mean(late) : 1 - mean(late)).toBeLessThan(0.3)
    }
  })

  it('Vortex has the whole page in pieces early, is dark in the middle and whole again at the end', () => {
    const T = VORTEX_TIMES
    for (const v of ['fromLeft', 'fromRight', 'fromTop', 'fromBottom'] as const) {
      const at = (u: number) => vortexFrame(v, u, W, H)
      const broken = at(0.26)
      expect(broken.home.leaving).toEqual([])
      expect(broken.flying.every((p) => p.leaving && p.alpha === 1)).toBe(true)
      // the cloud swells toward the viewer: its pieces lie further apart than on the page
      const spread = (f: VortexFrame) =>
        Math.max(...f.flying.map((p) => p.x)) - Math.min(...f.flying.map((p) => p.x))
      expect(spread(broken)).toBeGreaterThan(W * 0.98)
      expect(Math.max(...broken.flying.map((p) => Math.max(p.sx, p.sy)))).toBeGreaterThan(1.15)
      // then its pieces shrink and darken, and fade just before they are gone
      const old = (u: number) => at(u).flying.filter((p) => p.leaving)
      const sizes = old(0.44)
        .map((p) => Math.max(p.sx, p.sy))
        .sort((a, b) => a - b)
      // nearly every piece is still in the picture, as a speck
      expect(sizes.length).toBeGreaterThan(VORTEX_GRID.cols * VORTEX_GRID.rows * 0.8)
      expect(sizes[sizes.length >> 1]).toBeLessThan(0.65)
      expect(Math.min(...old(0.44).map((p) => p.shade))).toBeGreaterThan(0.05)
      expect(Math.max(...old(0.44).map((p) => p.alpha))).toBe(1)
      expect(Math.max(...old(T.dark - 0.005).map((p) => p.alpha))).toBeLessThan(0.3)
      expect(at(T.dark + 0.01).flying.some((p) => p.leaving)).toBe(false)
      expect(at(T.enter - 0.01).flying.some((p) => !p.leaving)).toBe(false)
      expect(at(T.land - 0.02).home.entering).toEqual([])
      const down = at(T.landed + 0.02)
      expect(down.flying).toEqual([])
      expect(down.home.entering).toEqual(
        Array.from({ length: VORTEX_GRID.rows }, (_, r) => [r, 0, VORTEX_GRID.cols]),
      )
    }
  })

  it('Vortex breaks up, thins out and lands at the pace of PowerPoint on wide and tall pages', () => {
    const cells = VORTEX_GRID.cols * VORTEX_GRID.rows
    const share = (runs: Array<[number, number, number]>) =>
      runs.reduce((n, [, from, to]) => n + to - from, 0) / cells
    // the share of the picture some piece covers
    const lit = (f: VortexFrame, w: number, h: number) => {
      const tw = w / f.cols
      const th = h / f.rows
      const on = new Uint8Array(w * h)
      const fill = (x: number, y: number, pw: number, ph: number) => {
        const x0 = Math.max(0, Math.round(x))
        const x1 = Math.min(w, Math.round(x) + Math.max(1, Math.round(pw)))
        const y1 = Math.min(h, Math.round(y) + Math.max(1, Math.round(ph)))
        for (let row = Math.max(0, Math.round(y)); row < y1; row++)
          if (x1 > x0) on.fill(1, row * w + x0, row * w + x1)
      }
      for (const [r, from, to] of [...f.home.leaving, ...f.home.entering])
        fill(from * tw, r * th, (to - from) * tw, th)
      for (const p of f.flying)
        fill(p.x - (tw * p.sx) / 2, p.y - (th * p.sy) / 2, tw * p.sx, th * p.sy)
      return on.reduce((n, v) => n + v, 0) / on.length
    }
    const near = (got: number, want: number) =>
      expect(Math.abs(got - want)).toBeLessThanOrEqual(0.05)
    for (const [w, h] of [
      [1920, 1080],
      [608, 1080],
    ] as const)
      for (const v of ['fromLeft', 'fromRight', 'fromTop', 'fromBottom'] as const) {
        const at = (u: number) => vortexFrame(v, u, w, h)
        for (const [u, left] of [
          [0.05, 0.81],
          [0.1, 0.6],
          [0.15, 0.39],
          [0.2, 0.18],
          [0.25, 0.01],
        ] as const)
          near(share(at(u).home.leaving), left)
        for (const [u, entered] of [
          [0.75, 0.02],
          [0.8, 0.19],
          [0.85, 0.42],
          [0.9, 0.63],
          [0.95, 0.84],
          [1, 1],
        ] as const)
          near(share(at(u).home.entering), entered)
        // the cloud turns one way round whatever the side named, so the side that breaks up
        // first is near the viewer From Left and From Top, far From Right and From Bottom
        const first = v === 'fromLeft' || v === 'fromTop'
        const paced = first
          ? [0.71, 0.44, 0.19, 0.22, 0.29, 0.46]
          : [0.63, 0.41, 0.25, 0.15, 0.28, 0.48]
        ;[0.2, 0.3, 0.4, 0.5, 0.6, 0.7].forEach((u, i) => near(lit(at(u), w, h), paced[i]!))
      }
  })

  it('Vortex is not a mirror image for the opposite side: its cloud thins out later', () => {
    // how much of the picture the pieces in the air could cover
    const cover = (v: 'fromLeft' | 'fromRight' | 'fromTop' | 'fromBottom', u: number) =>
      vortexFrame(v, u, W, H).flying.reduce((s, p) => s + p.sx * p.sy, 0) /
      (VORTEX_GRID.cols * VORTEX_GRID.rows)
    for (const [side, opposite] of [
      ['fromLeft', 'fromRight'],
      ['fromTop', 'fromBottom'],
    ] as const) {
      expect(cover(opposite, 0.35)).toBeGreaterThan(cover(side, 0.35) + 0.03)
      expect(cover(opposite, 0.4)).toBeGreaterThan(cover(side, 0.4) + 0.03)
      // the piece nearest the viewer is on the left or at the top either way
      for (const v of [side, opposite]) {
        const big = vortexFrame(v, 0.3, W, H).flying.reduce((p, q) =>
          q.sx * q.sy > p.sx * p.sy ? q : p,
        )
        expect(side === 'fromLeft' ? big.x / W : big.y / H).toBeLessThan(0.5)
      }
    }
  })

  it('Vortex shows the page entered later From Right and From Bottom, a piece here and there', () => {
    const cells = VORTEX_GRID.cols * VORTEX_GRID.rows
    for (const [w, h] of [
      [1920, 1080],
      [608, 1080],
    ] as const)
      for (const v of ['fromLeft', 'fromRight', 'fromTop', 'fromBottom'] as const) {
        const entered = (u: number) => vortexFrame(v, u, w, h).flying.filter((p) => !p.leaving)
        const light = (u: number) => entered(u).reduce((s, p) => s + p.alpha, 0) / cells
        if (v === 'fromLeft' || v === 'fromTop') {
          expect(light(0.5)).toBeGreaterThan(0.7)
          expect(entered(0.5).every((p) => p.alpha === 1)).toBe(true)
          continue
        }
        expect(light(0.5)).toBeLessThan(0.15)
        expect(light(0.55)).toBeGreaterThan(0.2)
        expect(light(0.55)).toBeLessThan(0.4)
        expect(light(0.6)).toBeGreaterThan(0.4)
        expect(light(0.6)).toBeLessThan(0.65)
        expect(light(0.73)).toBeGreaterThan(0.7)
        expect(entered(0.73).every((p) => p.alpha === 1)).toBe(true)
        // on both halves of the page at once, not from one side
        const across = v === 'fromRight'
        const half = (u: number, first: boolean) =>
          entered(u).filter(
            (p) => (across ? p.c < VORTEX_GRID.cols / 2 : p.r < VORTEX_GRID.rows / 2) === first,
          ).length
        for (const first of [true, false]) {
          expect(half(0.55, first) / half(0.73, first)).toBeGreaterThan(0.5)
          expect(half(0.55, first) / half(0.73, first)).toBeLessThan(0.85)
        }
      }
  })

  it('Vortex pieces turn edge-on, slope and darken in the air as PowerPoint plays them', () => {
    const mid = (a: number[]) => [...a].sort((x, y) => x - y)[a.length >> 1]!
    for (const [w, h] of [
      [1920, 1080],
      [608, 1080],
    ] as const)
      for (const v of ['fromLeft', 'fromRight', 'fromTop', 'fromBottom'] as const) {
        const across = v === 'fromLeft' || v === 'fromRight'
        const first = v === 'fromLeft' || v === 'fromTop'
        const at = (u: number) => vortexFrame(v, u, w, h).flying
        // how narrow a piece is along the travel against its other side
        const narrow = (u: number) => mid(at(u).map((p) => (across ? p.sx / p.sy : p.sy / p.sx)))
        const dark = (u: number) => at(u).reduce((s, p) => s + p.shade, 0) / at(u).length
        expect(narrow(0.1)).toBeGreaterThan(0.9)
        expect(narrow(0.35)).toBeGreaterThan(0.4)
        expect(narrow(0.35)).toBeLessThan(0.65)
        expect(narrow(0.45)).toBeGreaterThan(0.45)
        expect(narrow(0.45)).toBeLessThan(0.65)
        expect(narrow(0.6)).toBeGreaterThan(0.5)
        expect(narrow(0.6)).toBeLessThan(0.75)
        expect(narrow(0.9)).toBeGreaterThan(0.95)
        expect(dark(0.1)).toBeLessThan(0.02)
        expect(dark(0.45)).toBeGreaterThan(0.15)
        expect(dark(0.45)).toBeLessThan(first ? 0.35 : 0.4)
        expect(dark(0.9)).toBeLessThan(0.02)
        // the edges of a turned piece run toward the middle line, and only the edges along the
        // travel: one way for every piece of the page left, the other way for the page entered,
        // whichever side is named
        const off = (p: VortexPiece) => (across ? p.y - h / 2 : p.x - w / 2)
        const slope = (p: VortexPiece) => (across ? p.rise : p.lean)
        const way = (u: number, leaving: boolean) => {
          const ps = at(u).filter((p) => p.leaving === leaving)
          expect(ps.every((p) => (across ? p.lean : p.rise) === 0)).toBe(true)
          expect(Math.max(...ps.map((p) => Math.abs(slope(p))))).toBeLessThanOrEqual(1)
          const ways = ps
            .filter((p) => Math.abs(off(p)) > h * 0.05 && Math.abs(slope(p)) > 0.02)
            .map((p) => Math.sign(slope(p)) * Math.sign(off(p)))
          expect(ways.length).toBeGreaterThan(ps.length * 0.6)
          return ways.reduce((t, n) => t + n, 0) / ways.length
        }
        expect(way(0.3, true)).toBeLessThan(-0.9)
        expect(way(0.45, true)).toBeLessThan(-0.9)
        expect(way(0.6, false)).toBeGreaterThan(0.9)
        expect(way(0.7, false)).toBeGreaterThan(0.9)
        expect(mid(at(0.45).map((p) => Math.abs(slope(p))))).toBeGreaterThan(0.05)
        // the page entered fills the side that lands first well before the other
        const filled = (u: number, first: boolean) => {
          const ps = at(u).filter((p) => {
            const along = across ? p.c / VORTEX_GRID.cols : p.r / VORTEX_GRID.rows
            const last = v === 'fromLeft' || v === 'fromTop' ? along < 0.5 : along >= 0.5
            return !p.leaving && last !== first
          })
          return ps.reduce((s, p) => s + p.sx * p.sy * p.alpha, 0)
        }
        // when that side is the one near the viewer; From Right and From Bottom it is the far
        // one and the two halves fill about evenly
        for (const [u, most] of [
          [0.6, 2],
          [0.7, 1.5],
        ] as const) {
          const by = filled(u, true) / filled(u, false)
          if (first) expect(by).toBeGreaterThan(most)
          else {
            expect(by).toBeGreaterThan(0.8)
            expect(by).toBeLessThan(1.8)
          }
        }
      }
  })

  it('Vortex draws a turned piece sloped about its middle and darkened', () => {
    const f = vortexFrame('fromLeft', 0.45, W, H)
    const { ctx, calls } = recorder()
    drawMesh(ctx, 'prev' as never, 'next' as never, 'vortex', 'fromLeft', 0.45, W, H)
    const moved = named(calls, 'transform')
    const drawn = named(calls, 'drawImage').filter((c) => c.length === 10)
    expect(moved.length).toBe(drawn.length)
    expect(drawn.length).toBeGreaterThan(f.flying.length * 0.5)
    for (const c of moved) expect([c[1], c[3], c[4]]).toEqual([1, 0, 1])
    expect(moved.some((c) => Math.abs(c[2] as number) > 0.1)).toBe(true)
    // each piece is drawn about its own middle
    for (const c of drawn) {
      expect(c[6] as number).toBeCloseTo(-(c[8] as number) / 2, 6)
      expect(c[7] as number).toBeCloseTo(-(c[9] as number) / 2, 6)
    }
    // the shade is black laid over the piece: one more fill than the backdrop for most pieces
    expect(named(calls, 'fillRect').length).toBeGreaterThan(drawn.length * 0.9)
  })

  it('Vortex pieces are placed by the progress alone, far ones first', () => {
    const a = vortexFrame('fromTop', 0.6, W, H)
    expect(vortexFrame('fromTop', 0.6, W, H)).toEqual(a)
    expect(a.flying.length).toBeGreaterThan(500)
    // a page twice the size is the same picture twice the size
    const b = vortexFrame('fromTop', 0.6, 2 * W, 2 * H)
    expect(b.flying.length).toBe(a.flying.length)
    b.flying.forEach((p, i) => {
      expect(p.x).toBeCloseTo(2 * a.flying[i]!.x, 6)
      expect(p.y).toBeCloseTo(2 * a.flying[i]!.y, 6)
      expect(p.sx).toBeCloseTo(a.flying[i]!.sx, 9)
    })
  })

  it('Glitter turns hexagons or diamonds over from the side named', () => {
    // the cells already turned are the first path, clipped to the page entered
    const turned = (v: string) => {
      const calls = frame('glitter', v, 0.4)
      const end = calls.findIndex((c) => c[0] === 'clip')
      return calls.slice(0, end)
    }
    const starts = (v: string, k: 1 | 2) => named(turned(v), 'moveTo').map((c) => c[k] as number)
    expect(Math.max(...starts('hexagonsFromLeft', 1))).toBeLessThan(W * 0.7)
    expect(Math.min(...starts('hexagonsFromRight', 1))).toBeGreaterThan(W * 0.3)
    expect(Math.max(...starts('diamondsFromTop', 2))).toBeLessThan(H * 0.7)
    expect(Math.min(...starts('diamondsFromBottom', 2))).toBeGreaterThan(H * 0.3)
    const sides = (v: string) =>
      named(turned(v), 'lineTo').length / named(turned(v), 'moveTo').length + 1
    expect(sides('hexagonsFromLeft')).toBe(6)
    expect(sides('diamondsFromLeft')).toBe(4)
  })

  it('Honeycomb shows the page left in its first half and the page entered in its second', () => {
    expect(named(frame('honeycomb', null, 0.2), 'drawImage')).toEqual([['drawImage', 'prev', 0, 0]])
    expect(named(frame('honeycomb', null, 0.8), 'drawImage')).toEqual([['drawImage', 'next', 0, 0]])
    // half-way every cell has shrunk away
    expect(named(frame('honeycomb', null, 0.5), 'moveTo')).toEqual([])
  })
})

describe('the sheet', () => {
  it('gives the same fixed numbers every time, spread over 0..1', () => {
    const values = Array.from({ length: 2000 }, (_, i) => rnd(i, 7))
    expect(values).toEqual(Array.from({ length: 2000 }, (_, i) => rnd(i, 7)))
    expect(Math.min(...values)).toBeGreaterThanOrEqual(0)
    expect(Math.max(...values)).toBeLessThan(1)
    const mean = values.reduce((a, b) => a + b, 0) / values.length
    expect(mean).toBeGreaterThan(0.45)
    expect(mean).toBeLessThan(0.55)
    expect(rnd(3, 1)).not.toBe(rnd(3, 2))
  })

  it('covers the page whichever way it is cut', () => {
    expect(area(grid([0, 100, W], [0, 50, H]))).toBeCloseTo(W * H, 6)
    expect(area(grid([0, 100, W], [0, 50, H], () => true))).toBeCloseTo(W * H, 6)
    for (const alpha of [0, 0.3, 0.6]) {
      const m = bands(0, W, H, alpha, 40)
      expect(area(m)).toBeCloseTo(W * H, 6)
      for (const p of m.v) {
        expect(p.sx).toBeGreaterThanOrEqual(-1e-9)
        expect(p.sx).toBeLessThanOrEqual(W + 1e-9)
        expect(p.sy).toBeGreaterThanOrEqual(-1e-9)
        expect(p.sy).toBeLessThanOrEqual(H + 1e-9)
      }
    }
    expect(area(bands(W / 2, W, H, 0, 10))).toBeCloseTo((W * H) / 2, 6)
  })

  it('rolls over a cylinder without stretching: flat before the line, laid back beyond it', () => {
    const r = 10
    const c = 200
    const m = curl(grid([100, 190, 205, 220, 300], [0, H]), c, 0, r)
    const at = (x: number) => m.v.find((p) => p.sx === x && p.sy === 0)!
    expect([at(100).x, at(100).z]).toEqual([100, 0])
    expect([at(190).x, at(190).z]).toEqual([190, 0])
    // 5 along the roll: on the cylinder
    expect(at(205).x).toBeCloseTo(c + r * Math.sin(0.5), 9)
    expect(at(205).z).toBeCloseTo(r * (1 - Math.cos(0.5)), 9)
    // 100 past the line is more than half-way round: it lies flat on top, heading back
    expect(at(300).x).toBeCloseTo(c - (100 - Math.PI * r), 9)
    expect(at(300).z).toBe(2 * r)
    // only the faces that lifted are left to paint
    expect(m.tris.every((t) => [t.a, t.b, t.c].some((p) => p.z > 0))).toBe(true)
    expect(m.tris.length).toBe(6)
  })

  it('folds one side of a line over the other, rigidly, and remembers how the sheet lies', () => {
    const m = grid([0, 80, 160, 240, W], [0, 90, H])
    const corner = m.v.find((p) => p.sx === W && p.sy === 0)!
    const near = m.v.find((p) => p.sx === 240 && p.sy === H)!
    const gap = Math.hypot(corner.x - near.x, corner.y - near.y)
    // the right half turns over the middle line toward the viewer
    fold(m, 160, H, 160, 0, Math.PI / 2)
    expect(corner.x).toBeCloseTo(160, 9)
    expect(corner.z).toBeCloseTo(160, 9)
    expect(Math.hypot(corner.x - near.x, corner.y - near.y, corner.z - near.z)).toBeCloseTo(gap, 9)
    expect(m.v.filter((p) => p.sx <= 160).every((p) => p.x === p.sx && p.z === 0)).toBe(true)
    expect([corner.fx, corner.layer]).toEqual([W, 0])
    fold(m, 160, H, 160, 0, Math.PI / 2, true)
    expect(corner.x).toBeCloseTo(0, 9)
    expect(corner.z).toBeCloseTo(0, 9)
    expect(corner.fx).toBeCloseTo(0, 9)
    expect(corner.layer).toBe(1)
    // the next fold takes what now lies above the middle, both leaves of it
    fold(m, 160, 90, 0, 90, Math.PI / 2)
    expect(corner.y).toBeCloseTo(90, 9)
    expect(corner.z).toBeCloseTo(90, 9)
    expect(m.v.find((p) => p.sx === 0 && p.sy === 0)!.z).toBeCloseTo(90, 9)
    expect(m.v.find((p) => p.sx === 0 && p.sy === H)!.z).toBe(0)
  })

  it('draws a page off over its left edge without stretching it, the same all the way down', () => {
    const xs = Array.from({ length: 33 }, (_, i) => (W * i) / 32)
    const m = leaf(grid(xs, [0, 90, H]), W, 1, 0.3)
    const row = (y: number) => m.v.filter((p) => p.sy === y)
    const top = row(0)
    for (const y of [90, H])
      row(y).forEach((p, i) => {
        expect([p.x, p.z]).toEqual([top[i]!.x, top[i]!.z])
        expect(p.y).toBe(y)
      })
    const free = top[32]!
    expect([free.x, free.z]).toEqual([W * 0.7, 0])
    expect(top[28]!.x).toBeCloseTo(W * (28 / 32 - 0.3), 9)
    for (let i = 0; i < 16; i++) expect(top[i]!.z).toBeGreaterThan(top[i + 1]!.z)
    expect(top[0]!.z).toBeGreaterThan(W * 0.3)
    const length = top
      .slice(1)
      .reduce((sum, p, i) => sum + Math.hypot(p.x - top[i]!.x, p.z - top[i]!.z), 0)
    expect(length).toBeGreaterThan(W * 0.995)
    expect(length).toBeLessThanOrEqual(W + 1e-9)
    for (const p of leaf(grid(xs, [0, H]), W, 0, 0).v) expect([p.x, p.z]).toEqual([p.sx, 0])
  })

  it('makes the dart of the triangle under the middle of the top edge, on wide and tall pages', () => {
    for (const [w, h] of [
      [W, H],
      [240, 320],
    ] as const) {
      const body = dartBody(w, h)
      expect(area(body)).toBeCloseTo((0.8 * w * h) / 2, 6)
      for (const p of body.v)
        expect(Math.abs(p.sx - w / 2)).toBeLessThanOrEqual(0.4 * w * (p.sy / h) + 1e-9)
      const nose = (u: number) => dart(u, w, h).v[0]!
      const tail = (u: number) => dart(u, w, h).v[8 * 9 + 4]!
      expect([nose(0).x, nose(0).y, nose(0).z]).toEqual([w / 2, 0, 0])
      for (const u of [0.15, 0.3, 0.46, 0.7, 0.79]) {
        expect(nose(u).y).toBeLessThan(tail(u).y)
        expect(nose(u).z).toBeLessThan(tail(u).z)
        expect(nose(u).x).toBeGreaterThanOrEqual(tail(u).x)
      }
      expect(Math.hypot(nose(0.79).x - nose(0.46).x, nose(0.79).y - nose(0.46).y)).toBeLessThan(
        0.15 * h,
      )
      expect(nose(0.88).z).toBeLessThan(nose(0.79).z - h)
      // a rigid fold in the 4:3 page it is flown in: every face keeps its size there
      const wide = ((4 / 3) * h) / w
      const size = (m: Mesh) =>
        m.tris.reduce((sum, t) => {
          const [ux, uy, uz] = [(t.b.x - t.a.x) * wide, t.b.y - t.a.y, t.b.z - t.a.z]
          const [vx, vy, vz] = [(t.c.x - t.a.x) * wide, t.c.y - t.a.y, t.c.z - t.a.z]
          return sum + Math.hypot(uy * vz - uz * vy, uz * vx - ux * vz, ux * vy - uy * vx) / 2
        }, 0)
      expect(size(dart(0.6, w, h))).toBeCloseTo(area(body) * wide, 6)
    }
  })

  it('flies the dart the same way across a page of any shape: only its width is stretched', () => {
    const wide = dart(0.6, 320, 180)
    const tall = dart(0.6, 101.25, 180)
    wide.v.forEach((p, i) => {
      const q = tall.v[i]!
      expect(q.x / 101.25).toBeCloseTo(p.x / 320, 9)
      expect([q.y, q.z]).toEqual([p.y, p.z])
    })
    // at rest on a tall page the dart stands steeper than it lies on a wide one
    const slope = (w: number, h: number) => {
      const m = dart(0.6, w, h)
      const [nose, tail] = [m.v[0]!, m.v[8 * 9 + 4]!]
      return Math.abs(tail.y - nose.y) / Math.abs(tail.x - nose.x)
    }
    expect(slope(180, 320)).toBeGreaterThan(2 * slope(320, 180))
  })

  it('turns the leaf of Page Curl Double over the spine, its free edge trailing', () => {
    const half = () => bands(W / 2, W, H, 0, 8)
    for (const p of bookLeaf(half(), W / 2, 0, 0).v) expect([p.x, p.z]).toEqual([p.sx, 0])
    for (const p of bookLeaf(half(), W / 2, Math.PI, 0).v) {
      expect(p.x).toBeCloseTo(W - p.sx, 9)
      expect(p.z).toBeCloseTo(0, 9)
    }
    // leaving the spine upright with the edge a quarter turn behind: an arch over the half it left
    const arch = bookLeaf(half(), W / 2, Math.PI / 2, Math.PI / 2).v
    for (const p of arch) {
      expect(p.x).toBeGreaterThanOrEqual(W / 2 - 1e-9)
      expect(p.z).toBeGreaterThanOrEqual(-1e-9)
    }
    expect(Math.max(...arch.map((p) => p.x))).toBeLessThan(W)
    expect(Math.max(...arch.map((p) => p.z))).toBeGreaterThan(H * 0.2)
    let before = bookTurn(0)
    expect(before).toEqual({ lead: 0, lag: 0 })
    for (let u = 0.05; u <= 1; u += 0.05) {
      const now = bookTurn(u)
      expect(now.lead).toBeGreaterThanOrEqual(before.lead)
      expect(now.lag).toBeLessThanOrEqual(now.lead + 1e-9)
      before = now
    }
    expect(bookTurn(0.2).lead).toBeGreaterThan(Math.PI / 4)
    expect(bookTurn(0.45).lead).toBeGreaterThan(Math.PI / 2)
    expect(bookTurn(BOOK_DOWN)).toEqual({ lead: Math.PI, lag: 0 })
  })

  it('paints a sheet lying flat with the page itself, unshaded, and a face turned over with its back', () => {
    const flat = recorder()
    paintMesh(flat.ctx, 'prev' as never, grid([0, W], [0, H]), W, H, { light: 1, wash: 0.5 })
    expect(named(flat.calls, 'fill')).toHaveLength(2)
    for (const t of named(flat.calls, 'transform'))
      [1, 0, 0, 1, 0, 0].forEach((v, i) => expect(t[i + 1] as number).toBeCloseTo(v, 9))
    expect(named(flat.calls, 'fillStyle=').map((c) => c[1])).toEqual([
      'pattern:prev',
      'pattern:prev',
    ])

    const over = recorder()
    const m = grid([0, W], [0, H])
    fold(m, 0, H, 0, 0, Math.PI * 0.9)
    paintMesh(over.ctx, 'prev' as never, m, W, H, { back: 'next' as never, mirror: W, wash: 0.5 })
    const styles = named(over.calls, 'fillStyle=').map((c) => c[1])
    expect(styles).toContain('pattern:next')
    expect(styles).toContain('#fff')
    expect(styles).not.toContain('pattern:prev')
  })

  it('paints the far faces first', () => {
    const m = grid([0, W], [0, H])
    const lifted = grid([0, W], [0, H])
    for (const p of lifted.v) p.z = 20
    const { ctx, calls } = recorder()
    paintMesh(
      ctx,
      'prev' as never,
      { v: [...lifted.v, ...m.v], tris: [...lifted.tris, ...m.tris] },
      W,
      H,
    )
    const firstCorner = named(calls, 'moveTo').map((c) => c[1] as number)
    // the lifted copy is nearer the eye, so larger, and comes last
    expect(Math.min(...firstCorner.slice(0, 2))).toBeGreaterThan(Math.min(...firstCorner.slice(2)))
  })
})
