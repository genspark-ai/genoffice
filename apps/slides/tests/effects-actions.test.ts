import { describe, expect, it } from 'vitest'
import type { RenderNode } from '@genoffice/pptx-render'
import { mergeTargets, rerouteTargets, textEffectTargets } from '../src/renderer/effects-actions'

const shape = (id: string, extra: object = {}) =>
  ({ type: 'shape', sourceId: id, ...extra }) as unknown as RenderNode
const words = { text: { lines: [{ runs: [{ text: 'a' }] }] } }
const nodes: Record<string, { node: RenderNode; groupId?: string }> = {
  a: { node: shape('a', words) },
  b: { node: shape('b') },
  line: { node: shape('line', { line: { points: [0, 0, 1, 1] } }) },
  pic: { node: { type: 'picture', sourceId: 'pic' } as unknown as RenderNode },
  inner: { node: shape('inner', words), groupId: 'g' },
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
  it('Merge Shapes takes two or more top-level shapes, first selected first', () => {
    expect(mergeTargets(sel('b', 'a'))).toEqual(['b', 'a'])
    expect(mergeTargets(sel('a'))).toBeNull()
    expect(mergeTargets(sel('a', 'line'))).toBeNull()
    expect(mergeTargets(sel('a', 'pic'))).toBeNull()
    expect(mergeTargets(sel('a', 'inner'))).toBeNull()
    expect(mergeTargets(sel('a', 'g'))).toBeNull()
  })

  it('Reroute Connectors takes the connectors of the selection', () => {
    expect(rerouteTargets(sel('a', 'line', 'pic'))).toEqual(['line'])
    expect(rerouteTargets(sel('a', 'b'))).toEqual([])
  })

  it('Text Effects reaches shapes that hold text, through a selected group', () => {
    expect(textEffectTargets(sel('a', 'b', 'line', 'g'))).toEqual([
      { sourceId: 'a' },
      { sourceId: 'inner', groupId: 'g' },
    ])
  })
})
