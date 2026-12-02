import { describe, expect, it } from 'vitest'
import {
  MESH_KINDS,
  bands,
  curl,
  drawMesh,
  fold,
  grid,
  paintMesh,
  rnd,
  type Mesh,
  type MeshKind,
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

  it('Origami is one eight-faced bird, and Curtains lay nothing over the page entered', () => {
    expect(named(frame('origami', 'right', 0.4), 'beginPath')).toHaveLength(8)
    expect(named(frame('curtains', null, 0.2), 'fillRect')).toEqual([])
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

  it('Vortex breaks the page left up from the side named, and settles the page entered there last', () => {
    const flying = (v: string, u: number) => {
      const at = named(frame('vortex', v, u), 'translate')
      expect(at.length).toBeGreaterThan(10)
      const mean = (k: 1 | 2) => at.reduce((s, c) => s + (c[k] as number), 0) / at.length
      return [mean(1) - W / 2, mean(2) - H / 2]
    }
    for (const u of [0.08, 0.92]) {
      expect(flying('fromLeft', u)[0]).toBeLessThan(-W * 0.1)
      expect(flying('fromRight', u)[0]).toBeGreaterThan(W * 0.1)
      expect(flying('fromTop', u)[1]).toBeLessThan(-H * 0.1)
      expect(flying('fromBottom', u)[1]).toBeGreaterThan(H * 0.1)
    }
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
