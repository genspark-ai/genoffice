import { describe, expect, it, vi } from 'vitest'
import {
  SPATIAL_KINDS,
  SPATIAL_MOTION,
  affineThrough,
  drawSpatial,
  isSpatial,
  paintOrder,
  project,
  quadMesh,
  slopes,
  spatialScene,
  turn,
  turnShade,
  type Quad,
  type SpatialKind,
  type Vec3,
} from '../src/renderer/video-export/spatial-transitions'
import { MESH_KINDS } from '../src/renderer/video-export/mesh-transitions'
import { drawTransition } from '../src/renderer/video-export/transitions'
import { transitionVariantsOf } from '../src/renderer/transition-options'

const A = 16 / 9
const near = (a: number[], b: number[]) =>
  a.forEach((v, i) => expect(Math.abs(v - b[i]!)).toBeLessThan(1e-9))
const corners = (q: Quad): Vec3[] => {
  const at = (s: number, t: number): Vec3 => [
    q.o[0] + q.eu[0] * s + q.ev[0] * t,
    q.o[1] + q.eu[1] * s + q.ev[1] * t,
    q.o[2] + q.eu[2] * s + q.ev[2] * t,
  ]
  return [at(0, 0), at(1, 0), at(1, 1), at(0, 1)]
}
const atRest = (q: Quad) =>
  near(corners(q).flat(), [-A, -1, 0, A, -1, 0, A, 1, 0, -A, 1, 0]) ?? true

describe('the camera', () => {
  it('leaves the screen plane where it is and shrinks what is behind it', () => {
    expect(project([1.5, -1, 0], 3)).toEqual([1.5, -1, 3])
    near(project([1, 1, -3], 3), [0.5, 0.5, 6])
    near(project([1, 1, 1.5], 3), [2, 2, 1.5])
  })

  it('turns about a line: a quarter turn about y sends the right edge straight back', () => {
    near(turn('y', 90)([1, 0.5, 0]), [0, 0.5, -1])
    near(turn('x', 90)([0.5, 1, 0]), [0.5, 0, 1])
    near(turn('z', 90)([1, 0, 2]), [0, 1, 2])
    near(turn('y', -90, [-A, 0, 0])([0, 0, 0]), [-A, 0, A])
  })

  it('maps three points onto three points', () => {
    const m = affineThrough(
      [
        [0, 0],
        [10, 0],
        [0, 10],
      ],
      [
        [5, 5],
        [25, 5],
        [5, 35],
      ],
    )
    expect(m).toEqual([2, 0, 0, 3, 5, 5])
    expect(
      affineThrough(
        [
          [0, 0],
          [1, 1],
          [2, 2],
        ],
        [
          [0, 0],
          [1, 0],
          [0, 1],
        ],
      ),
    ).toBeNull()
  })
})

describe('how a quad is cut', () => {
  const flat: Quad = {
    page: 'prev',
    o: [-A, -1, 0],
    eu: [2 * A, 0, 0],
    ev: [0, 2, 0],
    src: [0, 0, 1, 1],
    alpha: 1,
    dim: 0,
  }

  it('draws a face square to the eye in one piece and a turned one in strips across the turn only', () => {
    expect(quadMesh(flat, 3)).toEqual({ s: [0, 1], t: [0, 1], nu: 1, nv: 1 })
    const [turned] = spatialScene('flip', 'right', 0.25, A)
    const mesh = quadMesh(turned!, 3)!
    expect(mesh.nu).toBeGreaterThan(4)
    expect(mesh.nv).toBe(1)
    expect(turnShade(flat, 0.5)).toBe(0)
    expect(turnShade(turned!, 0.5)).toBeGreaterThan(0)
  })

  it('follows the camera along a turned face: the slope at a point is where its neighbours land', () => {
    const [turned] = spatialScene('cube', 'fromRight', 0.4, A)
    const at = (u: number, v: number) =>
      project(
        [0, 1, 2].map((i) => turned!.o[i]! + turned!.eu[i]! * u + turned!.ev[i]! * v) as Vec3,
        3,
      )
    const [ds, dt] = slopes(turned!, 3, 0.3, 0.7)
    const e = 1e-6
    const here = at(0.3, 0.7)
    expect((at(0.3 + e, 0.7)[0] - here[0]) / e).toBeCloseTo(ds[0], 4)
    expect((at(0.3 + e, 0.7)[1] - here[1]) / e).toBeCloseTo(ds[1], 4)
    expect((at(0.3, 0.7 + e)[0] - here[0]) / e).toBeCloseTo(dt[0], 4)
    expect((at(0.3, 0.7 + e)[1] - here[1]) / e).toBeCloseTo(dt[1], 4)
    // the more pixels the two sides of the face differ by, the more strips
    expect(quadMesh(turned!, 3, 1080)!.nu).toBeGreaterThan(quadMesh(turned!, 3, 270)!.nu)
    expect(quadMesh(turned!, 3, 100000)!.nu).toBe(320)
  })

  it('leaves out a face seen from behind and the part of one that has passed the eye', () => {
    expect(quadMesh({ ...flat, eu: [-2 * A, 0, 0], o: [A, -1, 0] }, 3)).toBeNull()
    expect(quadMesh({ ...flat, o: [-A, -1, 3.5] }, 3)).toBeNull()
    // a wall running from the screen plane past the eye, seen from the right of it
    const wall: Quad = { ...flat, o: [-A, -1, 6], eu: [0, 0, -6], ev: [0, 2, 0] }
    const mesh = quadMesh(wall, 3)!
    expect(mesh.s[0]).toBeCloseTo(0.5 + 0.05 / 6, 6)
    expect(mesh.s[1]).toBe(1)
    expect(mesh.t).toEqual([0, 1])
  })

  it('paints the farthest first and keeps the given order at one distance', () => {
    const far = { ...flat, o: [-A, -1, -2] as Vec3, page: 'next' as const }
    expect(paintOrder([flat, far], 3).map((q) => q.page)).toEqual(['next', 'prev'])
    expect(paintOrder([far, flat], 3).map((q) => q.page)).toEqual(['next', 'prev'])
    const twin = { ...flat, page: 'next' as const }
    expect(paintOrder([twin, flat], 3).map((q) => q.page)).toEqual(['next', 'prev'])
  })
})

describe('the motion of each kind', () => {
  const all = SPATIAL_KINDS.flatMap((kind) =>
    transitionVariantsOf(kind).map((v) => [kind, v] as const),
  )

  it('covers the fourteen rigid kinds and none of the simulated ones', () => {
    expect([...SPATIAL_KINDS].sort()).toEqual(
      [
        'cube',
        'box',
        'rotate',
        'orbit',
        'flip',
        'doors',
        'window',
        'switch',
        'gallery',
        'conveyor',
        'ferrisWheel',
        'zoom',
        'flyThrough',
        'fallOver',
      ].sort(),
    )
    for (const kind of MESH_KINDS) expect(isSpatial(kind)).toBe(false)
    for (const kind of ['push', 'pan', 'fade', 'wipe']) expect(isSpatial(kind)).toBe(false)
    for (const kind of SPATIAL_KINDS) expect(transitionVariantsOf(kind).length).toBeGreaterThan(0)
  })

  it.each(all)(
    '%s %s starts with the page left on the screen and ends with the page entered there',
    (kind, v) => {
      const eye = SPATIAL_MOTION[kind].eye
      const outside = (q: Quad) => {
        const mesh = quadMesh(q, eye)!
        const seen = [
          [mesh.s[0], mesh.t[0]],
          [mesh.s[1], mesh.t[0]],
          [mesh.s[1], mesh.t[1]],
          [mesh.s[0], mesh.t[1]],
        ].map(([s, t]) =>
          project([0, 1, 2].map((i) => q.o[i]! + q.eu[i]! * s! + q.ev[i]! * t!) as Vec3, eye),
        )
        const xs = seen.map((c) => c[0])
        const ys = seen.map((c) => c[1])
        return (
          Math.min(...xs) >= A - 1e-6 ||
          Math.max(...xs) <= -A + 1e-6 ||
          Math.min(...ys) >= 1 - 1e-6 ||
          Math.max(...ys) <= -1 + 1e-6
        )
      }
      const drawn = (u: number) =>
        paintOrder(spatialScene(kind, v, u, A), eye).filter((q) => q.alpha > 0 && quadMesh(q, eye))
      // whatever is painted over the page that fills the screen is out of the frame
      const first = drawn(0)
      const left = first.filter((q) => q.page === 'prev')
      // doors and windows hold the page left as two halves
      if (left.length === 1) atRest(left[0]!)
      else expect(left.map((q) => q.src)).toHaveLength(2)
      for (const q of first.slice(first.lastIndexOf(left[left.length - 1]!) + 1))
        expect(outside(q)).toBe(true)
      const last = drawn(1)
      const entered = last.filter((q) => q.page === 'next')
      expect(entered).toHaveLength(1)
      atRest(entered[0]!)
      expect(entered[0]!.dim).toBe(0)
      expect(turnShade(entered[0]!, 1)).toBeLessThan(1e-9)
      for (const q of last.slice(last.indexOf(entered[0]!) + 1)) expect(outside(q)).toBe(true)
    },
  )

  const centre = (q: Quad): Vec3 => [
    q.o[0] + (q.eu[0] + q.ev[0]) / 2,
    q.o[1] + (q.eu[1] + q.ev[1]) / 2,
    q.o[2] + (q.eu[2] + q.ev[2]) / 2,
  ]
  const page = (kind: SpatialKind, v: string, u: number, which: 'prev' | 'next') =>
    spatialScene(kind, v as never, u, A).find((q) => q.page === which)!

  it('brings the new page in from the side the slide names', () => {
    for (const kind of ['cube', 'rotate', 'box', 'orbit', 'gallery'] as const) {
      expect(centre(page(kind, 'fromRight', 0.3, 'next'))[0]).toBeGreaterThan(0)
      expect(centre(page(kind, 'fromLeft', 0.3, 'next'))[0]).toBeLessThan(0)
      expect(centre(page(kind, 'fromRight', 0.3, 'prev'))[0]).toBeLessThan(0)
    }
    for (const kind of ['cube', 'rotate', 'box', 'orbit'] as const) {
      expect(centre(page(kind, 'fromBottom', 0.3, 'next'))[1]).toBeGreaterThan(0)
      expect(centre(page(kind, 'fromTop', 0.3, 'next'))[1]).toBeLessThan(0)
    }
    expect(centre(page('switch', 'right', 0.5, 'next'))[0]).toBeGreaterThan(0)
    expect(centre(page('switch', 'left', 0.5, 'next'))[0]).toBeLessThan(0)
    expect(centre(page('fallOver', 'right', 0.5, 'prev'))[0]).toBeGreaterThan(0)
    expect(centre(page('fallOver', 'left', 0.5, 'prev'))[0]).toBeLessThan(0)
  })

  it('keeps the faces of a cube joined along one edge, outside it and inside', () => {
    for (const kind of ['cube', 'box'] as const) {
      const [prev, next] = spatialScene(kind, 'fromRight', 0.4, A)
      const [, tr, br] = corners(prev!)
      const [tl, , , bl] = corners(next!)
      near([...tr!, ...br!], [...tl!, ...bl!])
      const [up, down] = spatialScene(kind, 'fromBottom', 0.4, A)
      near(
        [...corners(up!)[3]!, ...corners(up!)[2]!],
        [...corners(down!)[0]!, ...corners(down!)[1]!],
      )
    }
    // the shared edge of a cube comes toward the viewer, that of a box goes away
    const edge = (kind: SpatialKind) => {
      const m = SPATIAL_MOTION[kind]
      const back = (m.pull ?? 0) * A * Math.sin(Math.PI * 0.5)
      return corners(page(kind, 'fromRight', 0.5, 'prev'))[1]![2] + back
    }
    expect(edge('cube')).toBeGreaterThan(0)
    expect(edge('box')).toBeLessThan(0)
  })

  it('turns a flipped card over once, showing each page the right way round', () => {
    const eye = SPATIAL_MOTION.flip.eye
    const seen = (u: number) =>
      spatialScene('flip', 'right', u, A)
        .filter((q) => quadMesh(q, eye))
        .map((q) => q.page)
    expect(seen(0.2)).toEqual(['prev'])
    expect(seen(0.8)).toEqual(['next'])
    expect(centre(page('flip', 'right', 0.3, 'prev'))[2]).toBeLessThan(0)
    const [left] = corners(page('flip', 'right', 0.2, 'prev'))
    const [mirrored] = corners(page('flip', 'left', 0.2, 'prev'))
    expect(left![2]).toBeGreaterThan(0)
    expect(mirrored![2]).toBeLessThan(0)
  })

  it('opens doors on their outer edges, down the middle or across it', () => {
    const [next, a, b] = spatialScene('doors', 'vertical', 0.5, A)
    expect(next!.page).toBe('next')
    expect(centre(next!)[2]).toBeLessThan(0)
    expect(a!.src).toEqual([0, 0, 0.5, 1])
    expect(b!.src).toEqual([0.5, 0, 1, 1])
    near(corners(a!)[0]!, [-A, -1, 0])
    near(corners(b!)[1]!, [A, -1, 0])
    expect(corners(a!)[1]![2]).toBeGreaterThan(0)
    expect(corners(b!)[0]![2]).toBeGreaterThan(0)
  })

  it('goes through a window: its leaves swing away as they come up and fade, the new page flies in', () => {
    const [next, left, right] = spatialScene('window', 'vertical', 0.3, A)
    expect(left!.src).toEqual([0, 0, 0.5, 1])
    expect(right!.src).toEqual([0.5, 0, 1, 1])
    // the hinge comes straight at the viewer; the edge down the middle falls behind it
    expect(corners(left!)[0]![0]).toBeCloseTo(-A, 9)
    expect(corners(right!)[1]![0]).toBeCloseTo(A, 9)
    expect(corners(left!)[0]![2]).toBeGreaterThan(0)
    expect(corners(left!)[1]![2]).toBeLessThan(corners(left!)[0]![2])
    expect(corners(right!)[0]![2]).toBeLessThan(corners(right!)[1]![2])
    expect(left!.alpha).toBeGreaterThan(0.8)
    expect(left!.alpha).toBeLessThan(1)
    expect(next!.alpha).toBeCloseTo(0.3, 9)
    expect(centre(next!)[2]).toBeLessThan(-2)
    const [, top, bottom] = spatialScene('window', 'horizontal', 0.3, A)
    expect(top!.src).toEqual([0, 0, 1, 0.5])
    expect(corners(top!)[3]![2]).toBeLessThan(corners(top!)[0]![2])
    expect(corners(bottom!)[0]![2]).toBeLessThan(corners(bottom!)[3]![2])
    // the leaves are gone at six tenths, and the page is in place before it is fully shown
    const late = spatialScene('window', 'vertical', 0.75, A)
    expect(late.slice(1).map((q) => q.alpha)).toEqual([0, 0])
    atRest(late[0]!)
    expect(late[0]!.alpha).toBeCloseTo(0.75, 9)
  })

  it('runs a conveyor in three beats: back, along, forward', () => {
    for (const [v, from] of [
      ['fromRight', 1],
      ['fromLeft', -1],
    ] as const) {
      const early = page('conveyor', v, 0.25, 'prev')
      expect(centre(early)[0]).toBeCloseTo(0, 9)
      expect(centre(early)[2]).toBeLessThan(-0.3)
      // the belt is turned a little: the side the new page comes from is the nearer one
      expect(from * (corners(early)[1]![2] - corners(early)[0]![2])).toBeGreaterThan(0.2)
      expect(from * centre(page('conveyor', v, 0.25, 'next'))[0]).toBeGreaterThan(1.9 * A)
      expect(from * centre(page('conveyor', v, 0.5, 'prev'))[0]).toBeLessThan(-0.5)
      expect(from * centre(page('conveyor', v, 0.5, 'next'))[0]).toBeGreaterThan(0.5)
      near(centre(page('conveyor', v, 0.75, 'next')).slice(0, 2), [0, 0])
      expect(centre(page('conveyor', v, 0.75, 'next'))[2]).toBeLessThan(0)
    }
  })

  it('carries the pages down a wheel that leans toward the viewer', () => {
    for (const [v, from] of [
      ['fromRight', 1],
      ['fromLeft', -1],
    ] as const) {
      const leaving = centre(page('ferrisWheel', v, 0.3, 'prev'))
      expect(leaving[1]).toBeGreaterThan(0.5)
      expect(leaving[2]).toBeGreaterThan(0.5)
      expect(from * leaving[0]).toBeGreaterThan(0)
      const entering = centre(page('ferrisWheel', v, 0.7, 'next'))
      expect(entering[1]).toBeLessThan(-0.5)
      expect(entering[2]).toBeLessThan(-0.5)
      expect(from * entering[0]).toBeLessThan(0)
      // the page turns with the wheel but stays square to the line of sight
      const q = page('ferrisWheel', v, 0.3, 'prev')
      expect(q.eu[2]).toBeCloseTo(0, 9)
      expect(q.ev[2]).toBeCloseTo(0, 9)
      expect(from * q.eu[1]).toBeGreaterThan(0)
      // the new page starts later than the old one: there is a moment with neither in the frame
      near(centre(page('ferrisWheel', v, 0.3, 'next')), centre(page('ferrisWheel', v, 0, 'next')))
    }
  })

  it('keeps the page the wheel brings out of sight until the page left is on its way, on a page of any shape', () => {
    for (const aspect of [4 / 3, 16 / 10, 16 / 9, 9 / 16])
      for (const v of ['fromRight', 'fromLeft'] as const)
        for (const u of [0.02, 0.15, 0.3]) {
          const q = spatialScene('ferrisWheel', v, u, aspect).find((x) => x.page === 'next')!
          for (let s = 0; s <= 1; s += 0.05)
            for (let t = 0; t <= 1; t += 0.05) {
              const [x, y] = project(
                [
                  q.o[0] + q.eu[0] * s + q.ev[0] * t,
                  q.o[1] + q.eu[1] * s + q.ev[1] * t,
                  q.o[2] + q.eu[2] * s + q.ev[2] * t,
                ],
                SPATIAL_MOTION.ferrisWheel.eye,
              )
              expect(Math.abs(x) < aspect && Math.abs(y) < 1).toBe(false)
            }
        }
    // from half-way on it rides the wheel as before
    const q = spatialScene('ferrisWheel', 'fromRight', 0.7, A).find((x) => x.page === 'next')!
    expect(q.o[1]).toBeLessThan(0)
  })

  it('flies along the line of sight, and lands past the screen with a bounce', () => {
    expect(centre(page('zoom', 'in', 0.5, 'prev'))[2]).toBeGreaterThan(0)
    expect(centre(page('zoom', 'in', 0.5, 'next'))[2]).toBeLessThan(0)
    expect(centre(page('zoom', 'out', 0.5, 'prev'))[2]).toBeLessThan(0)
    expect(centre(page('zoom', 'out', 0.5, 'next'))[2]).toBeGreaterThan(0)
    expect(page('zoom', 'in', 0.25, 'prev').alpha).toBeLessThan(1)
    expect(centre(page('flyThrough', 'in', 0.8, 'next'))[2]).toBeLessThan(0)
    expect(centre(page('flyThrough', 'inWithBounce', 0.8, 'next'))[2]).toBeGreaterThan(0)
    expect(centre(page('flyThrough', 'outWithBounce', 0.8, 'next'))[2]).toBeLessThan(0)
    // flying in, the page left is past the viewer soon after half-way and the new one shows evenly
    expect(page('flyThrough', 'in', 0.5, 'prev').alpha).toBeCloseTo(0.55, 9)
    expect(centre(page('flyThrough', 'in', 0.65, 'prev'))[2]).toBeGreaterThan(
      SPATIAL_MOTION.flyThrough.eye,
    )
    expect(page('flyThrough', 'in', 0.5, 'next').alpha).toBeCloseTo(0.5, 9)
    expect(page('flyThrough', 'in', 1, 'prev').alpha).toBe(0)
    // the other three options move as they did
    expect(centre(page('flyThrough', 'out', 0.5, 'prev'))[2]).toBeCloseTo(-1.5, 9)
    expect(centre(page('flyThrough', 'inWithBounce', 0.5, 'prev'))[2]).toBeCloseTo(1.2, 9)
    expect(page('flyThrough', 'inWithBounce', 0.5, 'next').alpha).toBeCloseTo(0.75, 9)
  })

  it('lets the page left fall toward the viewer on its bottom edge', () => {
    const prev = page('fallOver', 'left', 0.6, 'prev')
    const [tl, , , bl] = corners(prev)
    expect(tl![2]).toBeGreaterThan(0)
    expect(bl![2]).toBeCloseTo(0, 9)
    expect(page('fallOver', 'left', 0.6, 'next').dim).toBeGreaterThan(0)
  })
})

describe('the frame drawn', () => {
  /** a context that records every call with its numbers rounded to a thousandth of a pixel */
  function recorder() {
    const calls: string[] = []
    const ctx = new Proxy(
      {},
      {
        get:
          (_t, name) =>
          (...args: unknown[]) =>
            calls.push(
              `${String(name)}(${args.map((a) => (typeof a === 'number' ? a.toFixed(3) : a)).join(',')})`,
            ),
        set: (_t, name, value) => {
          calls.push(`${String(name)}=${typeof value === 'number' ? value.toFixed(3) : value}`)
          return true
        },
      },
    )
    return { ctx: ctx as unknown as CanvasRenderingContext2D, calls }
  }
  const frame = (kind: SpatialKind, v: string | null, u: number, w = 320, h = 180) => {
    const { ctx, calls } = recorder()
    drawTransition(ctx, 'prev' as never, 'next' as never, kind, u, w, h, v as never)
    return calls
  }

  it.each(SPATIAL_KINDS)('%s draws the same frame from the same input', (kind) => {
    for (const v of transitionVariantsOf(kind))
      for (const u of [0, 0.25, 0.5, 0.75, 1]) expect(frame(kind, v, u)).toEqual(frame(kind, v, u))
  })

  it('goes through drawTransition for every kind, over black', () => {
    for (const kind of SPATIAL_KINDS) {
      const { ctx, calls } = recorder()
      drawSpatial(
        ctx,
        'prev' as never,
        'next' as never,
        kind,
        transitionVariantsOf(kind)[0]!,
        0.4,
        320,
        180,
      )
      expect(frame(kind, null, 0.4)).toEqual(calls)
      expect(calls.slice(0, 4)).toEqual([
        'save()',
        'globalAlpha=1.000',
        'fillStyle=#000',
        'fillRect(0.000,0.000,320.000,180.000)',
      ])
    }
  })

  it('lays the page that is square to the screen with one untransformed image', () => {
    const images = (calls: string[]) => calls.filter((c) => c.startsWith('drawImage'))
    const start = frame('cube', 'fromRight', 0)
    expect(images(start)).toEqual(['drawImage(prev,0.000,0.000)'])
    expect(start).toContain('transform(1.000,0.000,0.000,1.000,0.000,0.000)')
    expect(start.some((c) => c.startsWith('clip'))).toBe(false)
    const end = frame('cube', 'fromRight', 1)
    expect(images(end)).toEqual(['drawImage(next,0.000,0.000)'])
    expect(end.some((c) => c.startsWith('fill('))).toBe(false)
  })

  it('draws both pages mid-way in strips of their own pixels, with the turned faces darkened', () => {
    const mid = frame('cube', 'fromRight', 0.5)
    const strips = mid.filter((c) => c.startsWith('drawImage'))
    expect(strips.filter((c) => c.startsWith('drawImage(prev')).length).toBeGreaterThan(8)
    expect(strips.filter((c) => c.startsWith('drawImage(next')).length).toBeGreaterThan(8)
    // a strip is drawn from the part of the page it shows, to the same place under its own map
    for (const c of strips) {
      const n = c.slice(c.indexOf(',') + 1, -1).split(',')
      expect(n).toHaveLength(8)
      expect(n.slice(0, 4)).toEqual(n.slice(4))
      expect(Number(n[2])).toBeLessThan(40)
    }
    expect(mid.some((c) => c.startsWith('clip'))).toBe(false)
    expect(mid.filter((c) => c === 'fill()').length).toBe(2)
  })

  it('puts a see-through turned face together on a second canvas and lays it down once', () => {
    const direct = frame('window', 'vertical', 0.4)
    expect(direct.filter((c) => c.startsWith('drawImage(prev')).length).toBeGreaterThan(8)
    const layer = recorder()
    const made: number[][] = []
    class Second {
      width: number
      height: number
      constructor(w: number, h: number) {
        made.push([w, h])
        this.width = w
        this.height = h
      }
      getContext() {
        return layer.ctx
      }
    }
    vi.stubGlobal('OffscreenCanvas', Second)
    try {
      const layered = frame('window', 'vertical', 0.4)
      expect(made).toEqual([[320, 180]])
      // the strips go to the second canvas at full strength; the frame gets each leaf in one piece
      expect(layered.filter((c) => c.startsWith('drawImage(prev'))).toEqual([])
      expect(layered.filter((c) => /^drawImage\((?!prev|next)/.test(c)).length).toBe(2)
      expect(layer.calls.filter((c) => c.startsWith('drawImage(prev')).length).toBeGreaterThan(8)
      expect(layer.calls.find((c) => c.startsWith('globalAlpha='))).toBe('globalAlpha=1.000')
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('cuts finer on a larger frame, and puts the faces in the same place', () => {
    const count = (calls: string[]) => calls.filter((c) => c.startsWith('drawImage')).length
    const small = frame('doors', 'vertical', 0.5, 320, 180)
    const large = frame('doors', 'vertical', 0.5, 640, 360)
    expect(count(large)).toBeGreaterThan(count(small))
    const xy = (calls: string[]) =>
      calls
        .filter((c) => /^(moveTo|lineTo)/.test(c))
        .map((c) => c.slice(7, -1).split(',').map(Number))
    const a = xy(small)
    const b = xy(large)
    expect(a.length).toBe(8)
    a.forEach(([x, y], i) => {
      expect(b[i]![0]).toBeCloseTo(2 * x!, 2)
      expect(b[i]![1]).toBeCloseTo(2 * y!, 2)
    })
  })
})
