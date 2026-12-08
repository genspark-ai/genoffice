import { describe, expect, it } from 'vitest'
import type { GroupRenderNode, RenderNode } from '@genoffice/pptx-render'
import { mergeTargets, rerouteTargets, textEffectTargets } from '../src/renderer/effects-actions'

const shape = (id: string, extra: object = {}) =>
  ({ type: 'shape', sourceId: id, ...extra }) as unknown as RenderNode
const words = { text: { lines: [{ runs: [{ text: 'a' }] }] } }
const sub = (id: string) =>
  ({ type: 'group', sourceId: id, children: [] }) as unknown as GroupRenderNode
const top = sub('n')
const [left, right] = [sub('left'), sub('right')]
const nodes: Record<string, { node: RenderNode; groupId?: string; groups?: GroupRenderNode[] }> = {
  deepA: { node: shape('deepA'), groupId: 'n', groups: [top, left] },
  deepB: { node: shape('deepB'), groupId: 'n', groups: [top, left] },
  deepC: { node: shape('deepC'), groupId: 'n', groups: [top, right] },
  shallow: { node: shape('shallow'), groupId: 'n', groups: [top] },
  a: { node: shape('a', words) },
  b: { node: shape('b') },
  line: { node: shape('line', { line: { points: [0, 0, 1, 1], connected: true } }) },
  loose: { node: shape('loose', { line: { points: [0, 0, 1, 1] } }) },
  pic: { node: { type: 'picture', sourceId: 'pic' } as unknown as RenderNode },
  video: { node: { type: 'picture', sourceId: 'video', media: 'video' } as unknown as RenderNode },
  inner: { node: shape('inner', words), groupId: 'g' },
  bare: { node: shape('bare'), groupId: 'g' },
  innerLine: {
    node: shape('innerLine', { line: { points: [0, 0, 1, 1], connected: true } }),
    groupId: 'g',
  },
  elsewhere: { node: shape('elsewhere'), groupId: 'h' },
  g: {
    node: {
      type: 'group',
      sourceId: 'g',
      children: [shape('inner', words), shape('bare')],
    } as unknown as RenderNode,
  },
}
const sel = (...selectedIds: string[]) => ({
  selectedIds,
  findNodeCtx: (id: string) => nodes[id] ?? null,
})

describe('what the selection offers', () => {
  it('Merge Shapes takes two or more top-level shapes or pictures, first selected first', () => {
    expect(mergeTargets(sel('b', 'a'))).toEqual({ ids: ['b', 'a'] })
    expect(mergeTargets(sel('pic', 'a'))).toEqual({ ids: ['pic', 'a'] })
    expect(mergeTargets(sel('a'))).toBeNull()
    expect(mergeTargets(sel('a', 'line'))).toBeNull()
    expect(mergeTargets(sel('a', 'video'))).toBeNull()
    expect(mergeTargets(sel('a', 'g'))).toBeNull()
  })

  it('Merge Shapes takes no member of a group: of one group, one subgroup, two subgroups or two groups', () => {
    expect(mergeTargets(sel('inner', 'bare'))).toBeNull()
    expect(mergeTargets(sel('deepA', 'deepB'))).toBeNull()
    expect(mergeTargets(sel('deepA', 'deepC'))).toBeNull()
    expect(mergeTargets(sel('shallow', 'deepA'))).toBeNull()
    expect(mergeTargets(sel('inner', 'elsewhere'))).toBeNull()
    expect(mergeTargets(sel('a', 'inner'))).toBeNull()
    expect(mergeTargets(sel('inner', 'a'))).toBeNull()
  })

  it('Reroute Connectors takes the selected connectors that are joined to a shape', () => {
    expect(rerouteTargets(sel('a', 'line', 'loose', 'pic'))).toEqual([{ sourceId: 'line' }])
    expect(rerouteTargets(sel('loose'))).toEqual([])
    expect(rerouteTargets(sel('a', 'b'))).toEqual([])
    // a connector picked inside a group is named with its top-level group
    expect(rerouteTargets(sel('innerLine', 'bare'))).toEqual([
      { sourceId: 'innerLine', groupId: 'g' },
    ])
  })

  it('Text Effects reaches shapes that hold text, through a selected group', () => {
    expect(textEffectTargets(sel('a', 'b', 'line', 'g'))).toEqual([
      { sourceId: 'a' },
      { sourceId: 'inner', groupId: 'g' },
    ])
  })
})
