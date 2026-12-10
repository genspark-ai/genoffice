import { describe, it, expect } from 'vitest'
import type { SlideElement, TextElement } from '@genoffice/pptx-engine'
import { mergeOutlines, ringsArea, shapeOutline, type MergeMode } from '../src/merge-shapes'

const M = 1_000_000

function shape(
  prst: string | undefined,
  x: number,
  y: number,
  cx: number,
  cy: number,
  extra: Partial<TextElement> & { rotDeg?: number; flipH?: boolean; flipV?: boolean } = {},
): TextElement {
  const { rotDeg = 0, flipH = false, flipV = false, ...rest } = extra
  return {
    id: `el_${prst}_${x}_${y}`,
    type: 'shape',
    anchor: { spIndex: 0, originalXml: '', range: [0, 0] },
    transform: { offset: { x, y, cx, cy }, rot: rotDeg * 60000, flipH, flipV },
    ...(prst ? { presetGeometry: prst } : {}),
    ...rest,
  }
}

function merge(els: SlideElement[], mode: MergeMode) {
  return mergeOutlines(
    els.map((el) => shapeOutline(el)!),
    mode,
  )
}

const signed = (r: number[]) => {
  let a = 0
  for (let i = 0, j = r.length - 2; i < r.length; j = i, i += 2) {
    a += r[j]! * r[i + 1]! - r[i]! * r[j + 1]!
  }
  return a / 2
}

describe('mergeOutlines on two overlapping rects', () => {
  const a = shape('rect', 0, 0, 2 * M, 2 * M)
  const b = shape('rect', M, M, 2 * M, 2 * M)

  it('union covers both', () => {
    const [s, ...more] = merge([a, b], 'union')
    expect(more).toEqual([])
    expect(s!.box).toEqual({ x: 0, y: 0, cx: 3 * M, cy: 3 * M })
    expect(ringsArea(s!.rings)).toBe(7 * M * M)
    expect(s!.rings).toHaveLength(1)
    expect(s!.rings[0]).toHaveLength(16)
  })

  it('combine drops the overlap and stays one shape', () => {
    const r = merge([a, b], 'combine')
    expect(r).toHaveLength(1)
    expect(r[0]!.box).toEqual({ x: 0, y: 0, cx: 3 * M, cy: 3 * M })
    expect(ringsArea(r[0]!.rings)).toBe(6 * M * M)
  })

  it('intersect keeps the common square, path relative to its box', () => {
    const r = merge([a, b], 'intersect')
    expect(r).toHaveLength(1)
    expect(r[0]!.box).toEqual({ x: M, y: M, cx: M, cy: M })
    expect(ringsArea(r[0]!.rings)).toBe(M * M)
    const { w, h, cmds } = r[0]!.path
    expect([w, h]).toEqual([M, M])
    expect(cmds.map((c) => c.op).join('')).toBe('MLLLZ')
    const pts = cmds.filter((c) => c.op !== 'Z').map((c) => c.pts.join(','))
    expect(pts.sort()).toEqual(['0,0', `0,${M}`, `${M},0`, `${M},${M}`].sort())
  })

  it('subtract removes the others from the first', () => {
    const r = merge([a, b], 'subtract')
    expect(r).toHaveLength(1)
    expect(r[0]!.box).toEqual({ x: 0, y: 0, cx: 2 * M, cy: 2 * M })
    expect(ringsArea(r[0]!.rings)).toBe(3 * M * M)
    const reversed = merge([b, a], 'subtract')
    expect(reversed[0]!.box).toEqual({ x: M, y: M, cx: 2 * M, cy: 2 * M })
  })

  it('fragment yields every region as its own shape', () => {
    const r = merge([a, b], 'fragment')
    expect(r.map((s) => ringsArea(s.rings)).sort()).toEqual([M * M, 3 * M * M, 3 * M * M])
    expect(r.map((s) => s.box)).toContainEqual({ x: M, y: M, cx: M, cy: M })
    expect(r.every((s) => s.rings.length === 1)).toBe(true)
  })

  it('returns nothing when the result is empty', () => {
    const far = shape('rect', 10 * M, 0, M, M)
    expect(merge([a, far], 'intersect')).toEqual([])
    expect(merge([shape('rect', M, M, M / 2, M / 2), a], 'subtract')).toEqual([])
  })
})

describe('mergeOutlines geometry', () => {
  it('rect minus an inner rect leaves a hole wound against the exterior', () => {
    const outer = shape('rect', 0, 0, 3 * M, 3 * M)
    const inner = shape('rect', M, M, M, M)
    const [s] = merge([outer, inner], 'subtract')
    expect(s!.box).toEqual({ x: 0, y: 0, cx: 3 * M, cy: 3 * M })
    expect(s!.rings).toHaveLength(2)
    expect(signed(s!.rings[0]!)).toBe(9 * M * M)
    expect(signed(s!.rings[1]!)).toBe(-M * M)
    expect(ringsArea(s!.rings)).toBe(8 * M * M)
    expect(s!.path.cmds.filter((c) => c.op === 'M')).toHaveLength(2)
    expect(s!.path.cmds.filter((c) => c.op === 'Z')).toHaveLength(2)
  })

  it('honours rotation about the box centre', () => {
    const rotated = shape('rect', 0, 0, 2 * M, M, { rotDeg: 90 })
    const [s] = merge([rotated, shape('rect', M - 1000, 0, 2000, 2000)], 'union')
    expect(s!.box).toEqual({ x: M / 2, y: -M / 2, cx: M, cy: 2 * M })
    expect(ringsArea(s!.rings)).toBe(2 * M * M)
  })

  it('honours flips', () => {
    const corner = shape('rect', 0, 0, 0.4 * M, 0.4 * M)
    const plain = merge([shape('rtTriangle', 0, 0, M, M), corner], 'intersect')
    expect(ringsArea(plain[0]!.rings)).toBe(0.08 * M * M)
    expect(merge([shape('rtTriangle', 0, 0, M, M, { flipH: true }), corner], 'intersect')).toEqual(
      [],
    )
  })

  it('flattens an ellipse to within 1% of its area', () => {
    const e = shape('ellipse', 0, 0, 4 * M, 2 * M)
    const [s] = merge([e, shape('rect', 2 * M, M, 1000, 1000)], 'union')
    const exact = Math.PI * 2 * M * M
    expect(Math.abs(ringsArea(s!.rings) - exact) / exact).toBeLessThan(0.01)
    expect(s!.box).toEqual({ x: 0, y: 0, cx: 4 * M, cy: 2 * M })
    expect(s!.rings[0]!.length / 2).toBeLessThanOrEqual(72)
    for (const c of s!.path.cmds) for (const v of c.pts) expect(Number.isInteger(v)).toBe(true)
  })

  it('uses a custom geometry path scaled by the box', () => {
    const tri = shape(undefined, M, M, 2 * M, M, {
      customGeometry: { path: 'M 0 1 L 0.5 0 L 1 1 Z' },
    })
    const [s] = merge([tri, shape('rect', 2 * M, 1.5 * M, 1000, 1000)], 'union')
    expect(s!.box).toEqual({ x: M, y: M, cx: 2 * M, cy: M })
    expect(ringsArea(s!.rings)).toBe(M * M)
  })

  it('rounds corners of a roundRect', () => {
    const [s] = merge(
      [shape('roundRect', 0, 0, 2 * M, 2 * M), shape('rect', M, M, 1000, 1000)],
      'union',
    )
    const area = ringsArea(s!.rings)
    expect(area).toBeLessThan(4 * M * M)
    expect(area).toBeGreaterThan(3.9 * M * M)
  })
})

describe('shapeOutline', () => {
  it('has no outline for connectors and geometry-less shapes', () => {
    expect(shapeOutline(shape('straightConnector1', 0, 0, M, M))).toBeNull()
    expect(shapeOutline(shape('line', 0, 0, M, M))).toBeNull()
    expect(shapeOutline(shape(undefined, 0, 0, M, M, { noGeometry: true }))).toBeNull()
    expect(shapeOutline(shape('rect', 0, 0, 0, M))).toBeNull()
  })

  it('takes a picture by its frame, or by the shape it is cropped to', () => {
    const pic = (prst?: string) =>
      ({ ...shape(prst, 0, 0, M, M), type: 'picture' }) as unknown as SlideElement
    const area = (el: SlideElement) => ringsArea(merge([el], 'union')[0]!.rings)
    expect(area(pic())).toBe(M * M)
    expect(area(pic('ellipse')) / (M * M)).toBeCloseTo(Math.PI / 4, 2)
  })

  it('treats a text box without preset geometry as its box', () => {
    const outline = shapeOutline({ ...shape(undefined, 0, 0, M, M), type: 'text' })
    expect(outline).toHaveLength(1)
    expect(outline![0]![0]!.length).toBeGreaterThanOrEqual(4)
  })
})
