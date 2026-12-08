import type { GroupRenderNode, RenderNode } from '@genoffice/pptx-render'
import { describe, expect, it } from 'vitest'
import { paraCountOf } from '../src/renderer/animation-actions'
import type { ActionCtx } from '../src/renderer/action-context'
import { hitTrigger } from '../src/renderer/animation-play'
import { groupMatrix, multiply, type Matrix } from '../src/renderer/crop-frame'
import { findOnSlide, groupsMatrix, memberOnSlide } from '../src/renderer/group-members'

type Box = {
  x: number
  y: number
  w: number
  h: number
  centerX: number
  centerY: number
  rotationDeg: number
} & {
  flipH?: boolean
  flipV?: boolean
}
const box = (x: number, y: number, w: number, h: number, rotationDeg = 0, flip = ''): Box => ({
  x,
  y,
  w,
  h,
  centerX: x + w / 2,
  centerY: y + h / 2,
  rotationDeg,
  ...(flip.includes('h') ? { flipH: true } : {}),
  ...(flip.includes('v') ? { flipV: true } : {}),
})
const shape = (id: string, b: Box, lines = 0) =>
  ({
    id: `r_${id}`,
    sourceId: id,
    type: 'shape',
    box: b,
    ...(lines ? { text: { lines: Array.from({ length: lines }, () => ({})) } } : {}),
  }) as unknown as RenderNode
const group = (id: string, b: Box, children: RenderNode[]) =>
  ({ id: `r_${id}`, sourceId: id, type: 'group', box: b, children }) as unknown as GroupRenderNode

const near = (m: Matrix, n: Matrix) => m.forEach((v, i) => expect(v).toBeCloseTo(n[i]!, 6))

describe('a member of a group drawn where it stands on the slide', () => {
  const turns: Array<[number, string]> = [
    [0, ''],
    [90, ''],
    [30, ''],
    [0, 'h'],
    [0, 'v'],
    [45, 'h'],
    [200, 'hv'],
    [310, 'v'],
  ]

  it('draws the same picture as inside its groups, whatever their turn and flip', () => {
    for (const [outerDeg, outerFlip] of turns) {
      for (const [innerDeg, innerFlip] of turns) {
        for (const [ownDeg, ownFlip] of [turns[0]!, turns[2]!, turns[5]!, turns[7]!]) {
          const leaf = shape('leaf', box(10, 20, 60, 30, ownDeg, ownFlip))
          const inner = group('inner', box(120, 10, 100, 80, innerDeg, innerFlip), [leaf])
          const outer = group('outer', box(100, 100, 300, 200, outerDeg, outerFlip), [inner])
          const flat = memberOnSlide(leaf, [outer, inner])
          near(groupMatrix(flat.box), multiply(groupsMatrix([outer, inner]), groupMatrix(leaf.box)))
          // each flip keeps its own parity: text is set readable by it
          const odd = (f: string, at: string) => f.includes(at)
          expect(!!flat.box.flipH).toBe(
            [outerFlip, innerFlip, ownFlip].filter((f) => odd(f, 'h')).length % 2 === 1,
          )
          expect(!!flat.box.flipV).toBe(
            [outerFlip, innerFlip, ownFlip].filter((f) => odd(f, 'v')).length % 2 === 1,
          )
          // letter pieces are turned about the box's own centre fields
          expect(flat.box.centerX).toBeCloseTo(flat.box.x + 30, 6)
          expect(flat.box.centerY).toBeCloseTo(flat.box.y + 15, 6)
          expect(flat.box.w).toBe(60)
          expect(flat.box.h).toBe(30)
        }
      }
    }
  })

  it('is flattened one group at a time to the same place', () => {
    const leaf = shape('leaf', box(10, 20, 60, 30, 15))
    const inner = group('inner', box(120, 10, 100, 80, 90, 'h'), [leaf])
    const outer = group('outer', box(100, 100, 300, 200, 40, 'v'), [inner])
    const innerOnSlide = memberOnSlide(inner, [outer])
    near(
      groupMatrix(memberOnSlide(leaf, [innerOnSlide]).box),
      groupMatrix(memberOnSlide(leaf, [outer, inner]).box),
    )
    expect(memberOnSlide(leaf, [])).toBe(leaf)
  })
})

describe('a member of a group is an object of the slide', () => {
  const d = shape('d', box(50, 0, 50, 100), 3)
  const inner = group('inner', box(100, 0, 100, 100, 90), [shape('c', box(0, 0, 50, 100)), d])
  const outer = group('outer', box(100, 100, 200, 100), [shape('a', box(0, 0, 100, 100)), inner])
  const solo = shape('solo', box(500, 100, 100, 100), 2)
  const diagram = { ...group('dgm', box(0, 300, 100, 100), [shape('pic', box(0, 0, 10, 10))]) }
  ;(diagram as { smartArt?: unknown }).smartArt = { layout: 'x', items: [] }
  const nodes = [outer, solo, diagram]
  const ctx = { slides: [{ nodes }], current: 0 } as unknown as ActionCtx

  it('at any depth, under the groups it is in', () => {
    expect(findOnSlide(nodes, 'd')?.groups.map((g) => g.sourceId)).toEqual(['outer', 'inner'])
    // the shapes a diagram is drawn with are not objects of the slide
    expect(findOnSlide(nodes, 'pic')).toBeNull()
  })

  it('its paragraphs are counted without the group being entered', () => {
    expect(paraCountOf(ctx, 'd')).toBe(3)
    expect(paraCountOf(ctx, 'solo')).toBe(2)
    expect(paraCountOf(ctx, 'outer')).toBe(0)
  })

  it('a click in the show on a member fires nothing, and the member covers a trigger under it', () => {
    const under = { ...shape('button', box(0, 0, 960, 540)) }
    const ids = new Set(['c', 'd', 'inner', 'button'])
    // the inner group is turned a quarter: its left member is drawn in its upper half
    expect(hitTrigger([under, outer], 250, 125, ids, new Map())).toBeNull()
    expect(hitTrigger([under, outer], 250, 175, ids, new Map())).toBeNull()
    expect(hitTrigger([under, outer], 250, 125, ids, new Map([['c', { hidden: true }]]))).toBe(
      'button',
    )
    expect(hitTrigger([under, outer], 50, 300, ids, new Map())).toBe('button')
    expect(hitTrigger([under, outer], 250, 125, new Set(['outer']), new Map())).toBe('outer')
  })
})
