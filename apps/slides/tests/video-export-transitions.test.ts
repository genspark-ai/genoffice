import { describe, expect, it } from 'vitest'
import {
  WHOLE_PAGE,
  cornerReveal,
  cubicBezier,
  drawTransition,
  entryOffset,
  revealRects,
} from '../src/renderer/video-export/transitions'
import { MESH_KINDS } from '../src/renderer/video-export/mesh-transitions'
import { isSpatial } from '../src/renderer/video-export/spatial-transitions'
import {
  TRANSITION_GALLERY,
  TRANSITION_KINDS,
  transitionVariantsOf,
} from '../src/renderer/transition-options'

describe('cubicBezier', () => {
  it('pins the ends and is monotonic', () => {
    const ease = cubicBezier(0.25, 0.1, 0.25, 1)
    expect(ease(0)).toBe(0)
    expect(ease(1)).toBe(1)
    let prev = 0
    for (let i = 1; i <= 20; i++) {
      const v = ease(i / 20)
      expect(v).toBeGreaterThanOrEqual(prev)
      prev = v
    }
  })

  it('matches the CSS ease curve at its midpoint', () => {
    // cubic-bezier(0.25, 0.1, 0.25, 1) at x = 0.5 is ≈ 0.8024
    expect(cubicBezier(0.25, 0.1, 0.25, 1)(0.5)).toBeCloseTo(0.8024, 3)
  })

  it('ease-out stays above linear', () => {
    const out = cubicBezier(0, 0, 0.58, 1)
    expect(out(0.3)).toBeGreaterThan(0.3)
  })
})

describe('transition direction in an exported frame', () => {
  const W = 200
  const H = 100

  it('brings the entering page in from the side named, to rest at the origin', () => {
    expect(entryOffset('fromBottom', 0, W, H)).toEqual([0, H])
    expect(entryOffset('fromTop', 0, W, H)).toEqual([0, -H])
    expect(entryOffset('fromLeft', 0.5, W, H)).toEqual([-W / 2, 0])
    expect(entryOffset('fromRight', 0.5, W, H)).toEqual([W / 2, 0])
    for (const side of ['fromBottom', 'fromTop', 'fromLeft', 'fromRight'] as const) {
      expect(entryOffset(side, 1, W, H).map(Math.abs)).toEqual([0, 0])
    }
  })

  it('reveals from the edge named, and a closing split from both edges at once', () => {
    expect(revealRects('fromRight', 0.25, W, H)).toEqual([[150, 0, 50, H]])
    expect(revealRects('fromLeft', 0.25, W, H)).toEqual([[0, 0, 50, H]])
    expect(revealRects('fromTop', 0.25, W, H)).toEqual([[0, 0, W, 25]])
    expect(revealRects('fromBottom', 0.25, W, H)).toEqual([[0, 75, W, 25]])
    expect(revealRects('horizontalOut', 0.5, W, H)).toEqual([[0, 25, W, 50]])
    expect(revealRects('verticalOut', 0.5, W, H)).toEqual([[50, 0, 100, H]])
    expect(revealRects('horizontalIn', 0.5, W, H)).toEqual([
      [0, 0, W, 25],
      [0, 75, W, 25],
    ])
    expect(revealRects('verticalIn', 0.5, W, H)).toEqual([
      [0, 0, 50, H],
      [150, 0, 50, H],
    ])
  })

  /** a canvas context that only records where images and clip rects go */
  function recorder() {
    const calls: Array<[string, ...number[]]> = []
    const ctx = {
      globalAlpha: 1,
      save() {},
      restore() {},
      beginPath() {},
      clip() {},
      rect: (...a: number[]) => calls.push(['rect', ...a]),
      drawImage: (img: string, x: number, y: number) =>
        calls.push([img, Math.round(x) || 0, Math.round(y) || 0]),
    }
    return { ctx: ctx as unknown as CanvasRenderingContext2D, calls }
  }
  const frame = (
    kind: Parameters<typeof drawTransition>[3],
    variant: Parameters<typeof drawTransition>[7],
    u = 0,
  ) => {
    const { ctx, calls } = recorder()
    drawTransition(ctx, 'prev' as never, 'next' as never, kind, u, W, H, variant)
    return calls
  }

  it('Dynamic Content holds the backgrounds and moves only the content, when it is given them apart', () => {
    const held = (kind: Parameters<typeof drawTransition>[3], u: number) => {
      const { ctx, calls } = recorder()
      drawTransition(ctx, 'prev' as never, 'next' as never, kind, u, W, H, null, {
        prev: 'bgPrev' as never,
        next: 'bgNext' as never,
      })
      return calls
    }
    // both backgrounds stay at the origin; the content travels as the whole page used to
    const whole = frame('pan', null, 0.5)
    expect(held('pan', 0.5)).toEqual([['bgPrev', 0, 0], ['bgNext', 0, 0], ...whole])
    expect(whole.some(([, x, y]) => x !== 0 || y !== 0)).toBe(true)
    // any other kind moves the page whole, backgrounds or not
    expect(held('push', 0.5)).toEqual(frame('push', null, 0.5))
    // Pan sets off gently, is past half-way a third of the way in, and settles slowly
    const left = (u: number) =>
      Math.max(...frame('pan', null, u)[1]!.slice(1).map(Number).map(Math.abs))
    expect(left(0.1) / Math.max(W, H)).toBeGreaterThan(0.45)
    expect(left(0.1)).toBeGreaterThan(left(0.35) * 1.7)
    expect(left(0.7)).toBeLessThan(left(0.35) / 4)
  })

  it("plays each kind's own direction when the slide sets none, as the show does", () => {
    expect(frame('push', null)).toEqual([
      ['prev', 0, 0],
      ['next', 0, H],
    ])
    expect(frame('cover', null)).toEqual([
      ['prev', 0, 0],
      ['next', W, 0],
    ])
    // a wipe with no direction in the file is from the right
    expect(frame('wipe', null, 1)).toEqual([
      ['prev', 0, 0],
      ['rect', 0, 0, W, H],
      ['next', 0, 0],
    ])
    expect(frame('wipe', null)[1]).toEqual(['rect', W, 0, 0, H])
    // Split opens with PowerPoint's first choice, Vertical Out
    expect(frame('split', null)[1]).toEqual(['rect', W / 2, 0, 0, H])
  })

  it('follows the direction the slide sets, and ignores one the kind does not have', () => {
    expect(frame('push', 'fromLeft')).toEqual([
      ['prev', 0, 0],
      ['next', -W, 0],
    ])
    expect(frame('push', 'fromLeft', 1)).toEqual([
      ['prev', W, 0],
      ['next', 0, 0],
    ])
    expect(frame('cover', 'fromTop')[1]).toEqual(['next', 0, -H])
    expect(frame('wipe', 'fromLeft')[1]).toEqual(['rect', 0, 0, 0, H])
    // Uncover: the page left slides off over the new one
    expect(frame('pull', 'fromBottom', 1)).toEqual([
      ['next', 0, 0],
      ['prev', 0, -H],
    ])
    expect(frame('split', 'verticalIn').filter((c) => c[0] === 'rect')).toHaveLength(2)
    expect(frame('wipe', 'verticalOut')).toEqual(frame('wipe', null))
  })

  it('brings a page in from a corner along both axes', () => {
    expect(entryOffset('fromTopRight', 0, W, H)).toEqual([W, -H])
    expect(entryOffset('fromBottomLeft', 0.5, W, H)).toEqual([-W / 2, H / 2])
    expect(frame('cover', 'fromBottomRight')[1]).toEqual(['next', W, H])
    expect(frame('pull', 'fromTopLeft', 1)[1]).toEqual(['prev', W, H])
  })

  it('wipes from a corner with a diagonal edge that ends on the whole page', () => {
    expect(cornerReveal('fromTopLeft', 0.25, W, H)).toEqual([
      [0, 0],
      [W / 2, 0],
      [0, H / 2],
    ])
    expect(cornerReveal('fromBottomRight', 0.25, W, H)).toEqual([
      [W, H],
      [W / 2, H],
      [W, H / 2],
    ])
    expect(cornerReveal('fromTopRight', 1, W, H)).toEqual([
      [W, 0],
      [0, 0],
      [0, H],
      [0, H],
      [W, H],
    ])
  })
})

describe('every transition of the gallery', () => {
  /** a context that takes any call and records which page each drawImage paints */
  function anyContext() {
    const drawn: string[] = []
    const gradient = { addColorStop() {} }
    const ctx = new Proxy(
      {},
      {
        get: (_t, name) => {
          if (name === 'drawImage') return (img: string) => drawn.push(img)
          if (name === 'createLinearGradient') return () => gradient
          return () => undefined
        },
        set: () => true,
      },
    )
    return { ctx: ctx as unknown as CanvasRenderingContext2D, drawn }
  }
  const all = TRANSITION_KINDS.filter(
    (k): k is Parameters<typeof drawTransition>[3] =>
      k !== 'none' && k !== 'random' && k !== 'morph',
  ).flatMap((kind) => {
    const variants = transitionVariantsOf(kind)
    return (variants.length ? variants : [null]).map((v) => [kind, v] as const)
  })

  it.each(all)('%s %s starts on the page left and ends on the page entered', (kind, variant) => {
    for (const u of [0, 0.01, 0.37, 0.5, 0.82, 1]) {
      const { ctx, drawn } = anyContext()
      drawTransition(ctx, 'prev' as never, 'next' as never, kind, u, 200, 100, variant)
      // mid-way a frame may be black (through black, a card seen edge-on)
      if (u === 1) expect(drawn).toContain('next')
      if (u === 0 && kind !== 'cut') expect(drawn).toContain('prev')
    }
  })

  it('names the transitions drawn as a simulation, and the ones that move the whole page', () => {
    expect(MESH_KINDS).toContain('pageCurl')
    expect(MESH_KINDS).not.toContain('wipe')
    expect(MESH_KINDS).toHaveLength(15)
    for (const kind of MESH_KINDS) {
      expect(TRANSITION_KINDS).toContain(kind)
      expect(isSpatial(kind)).toBe(false)
    }
    expect([...WHOLE_PAGE].sort()).toEqual([...TRANSITION_GALLERY.dynamic].sort())
  })
})
