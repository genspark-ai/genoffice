import type { GroupRenderNode, RenderNode } from '@genoffice/pptx-render'
import { describe, expect, it } from 'vitest'
import { dblClickActionFor } from '../src/renderer/dblclick-action'
import {
  findMember,
  inFlippedGroup,
  leafMembers,
  memberAt,
  memberAtPlace,
  memberCorners,
  memberPlace,
  memberSlideBox,
  pickFor,
} from '../src/renderer/group-members'
import { nextTabStop, tabStops } from '../src/renderer/tab-walk'

const box = (x: number, y: number, w: number, h: number, rotationDeg = 0, flipH = false) => ({
  x,
  y,
  w,
  h,
  rotationDeg,
  ...(flipH ? { flipH } : {}),
})
const shape = (id: string, b: ReturnType<typeof box>) =>
  ({ id: `r_${id}`, sourceId: id, type: 'shape', box: b }) as unknown as RenderNode
const group = (id: string, b: ReturnType<typeof box>, children: RenderNode[]) =>
  ({ id: `r_${id}`, sourceId: id, type: 'group', box: b, children }) as unknown as GroupRenderNode

// outer 200x100 at (100,100); inner 100x100 at its right half, turned 90°: [c | d] becomes c over d
const c = shape('c', box(0, 0, 50, 100))
const d = shape('d', box(50, 0, 50, 100))
const inner = group('inner', box(100, 0, 100, 100, 90), [c, d])
const a = shape('a', box(0, 0, 100, 100))
const outer = group('outer', box(100, 100, 200, 100), [a, inner])

const round = (pts: Array<[number, number]>) => pts.map(([x, y]) => [Math.round(x), Math.round(y)])

describe('a member of a group inside a group', () => {
  it('hands a chart pick down through every group above the chart, and to no other node', () => {
    const pick = { sourceId: 'd', element: 'title' }
    expect([outer, inner, d].map((n) => pickFor(n, pick))).toEqual([pick, pick, pick])
    expect([a, c].map((n) => pickFor(n, pick))).toEqual([null, null])
    expect(pickFor(outer, null)).toBeNull()
  })

  it('is found with the groups above it, and found again by its place', () => {
    expect(findMember(outer, 'd')?.groups.map((g) => g.sourceId)).toEqual(['outer', 'inner'])
    expect(findMember(outer, 'inner')?.groups.map((g) => g.sourceId)).toEqual(['outer'])
    expect(findMember(outer, 'outer')).toBeNull()
    expect(memberPlace(outer, 'd')).toEqual([1, 1])
    expect(memberAtPlace(outer, [1, 1])).toBe(d)
    expect(memberAtPlace(outer, [1, 5])).toBeNull()
    expect(leafMembers(outer).map((n) => n.sourceId)).toEqual(['a', 'c', 'd'])
  })

  it('is the one a click lands on, not the group it sits in', () => {
    expect(memberAt(outer, 50, 50)?.sourceId).toBe('a')
    // the inner group is turned a quarter: its left member is drawn in its upper half
    expect(memberAt(outer, 150, 25)?.sourceId).toBe('c')
    expect(memberAt(outer, 150, 75)?.sourceId).toBe('d')
    expect(memberAt(outer, 250, 50)).toBeNull()
  })

  it('stands on the slide where its groups carry it', () => {
    const m = findMember(outer, 'd')!
    expect(round(memberCorners(m))).toEqual([
      [300, 150],
      [300, 200],
      [200, 200],
      [200, 150],
    ])
    expect(inFlippedGroup(m.groups)).toBe(false)
    const onSlide = memberSlideBox(m.node, m.groups).box
    expect(
      [onSlide.x, onSlide.y, onSlide.w, onSlide.h, onSlide.rotationDeg].map(Math.round),
    ).toEqual([225, 125, 50, 100, 90])
    const flipped = group('f', box(0, 0, 100, 100, 0, true), [shape('x', box(0, 0, 10, 10))])
    expect(inFlippedGroup(findMember(flipped, 'x')!.groups)).toBe(true)
  })

  it('is walked by Tab after the group it sits in', () => {
    const after = shape('z', box(0, 0, 10, 10))
    const stops = tabStops([outer, after])
    expect(stops).toEqual([
      { id: 'outer' },
      { id: 'a', groupId: 'outer' },
      { id: 'inner', groupId: 'outer' },
      { id: 'c', groupId: 'outer' },
      { id: 'd', groupId: 'outer' },
      { id: 'z' },
    ])
    expect(nextTabStop(stops, { id: 'd', groupId: 'outer' }, 1)).toEqual({ id: 'z' })
    expect(nextTabStop(stops, { id: 'z' }, -1)).toEqual({ id: 'd', groupId: 'outer' })
  })

  it('a group picked inside the entered group is entered by a double-click', () => {
    const ctx = { editable: false, insideGroup: true, canEnterGroup: true, canPlayMedia: false }
    expect(dblClickActionFor(inner, ctx)).toEqual({ kind: 'enterGroup' })
  })
})
