import { describe, it, expect } from 'vitest'
import {
  addChart,
  addElement,
  addInk,
  addModel3d,
  createBlankPptx,
  openPptx,
  savePptx,
  solidPng,
  type ChartElement,
  type GroupElement,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import {
  buildRenderSlide,
  type ChartRenderNode,
  type GroupRenderNode,
  type PictureRenderNode,
} from '@genoffice/pptx-render'
import { runTxn } from '../src/ops/index'

const M = 914400
const DATA = { categories: ['A', 'B'], series: [{ name: 'East', values: [1, 2] }] }

const nodes = (opened: OpenedPptx) =>
  buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, { fitWidthPx: 960 }).nodes

describe('groupElements with a chart', () => {
  it('groups a chart with a shape; the member is drawn as a chart', async () => {
    const opened = await openPptx(await createBlankPptx())
    addElement(opened.deck.slides[0]!, { kind: 'rect', offset: { x: 0, y: 0, cx: M, cy: M } })
    addChart(opened, 0, { kind: 'bar', ...DATA, offset: { x: 2 * M, y: 0, cx: 4 * M, cy: 3 * M } })
    expect(nodes(opened).map((n) => [n.type, !!n.noGroup])).toEqual([
      ['shape', false],
      ['chart', false],
    ])
    const r = runTxn(opened, {
      ops: [
        {
          op: 'groupElements',
          target: { slide: 0 },
          els: opened.deck.slides[0]!.elements.map((e) => e.id),
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const group = nodes(opened)[0] as GroupRenderNode
    expect(group.children.map((c) => c.type)).toEqual(['shape', 'chart'])
  })

  it('groups an extended chart and ink with a shape, drawn as they are at the top level', async () => {
    const opened = await openPptx(await createBlankPptx())
    addElement(opened.deck.slides[0]!, { kind: 'rect', offset: { x: 0, y: 0, cx: M, cy: M } })
    addChart(opened, 0, {
      kind: 'funnel',
      ...DATA,
      offset: { x: 2 * M, y: 0, cx: 4 * M, cy: 3 * M },
    })
    addInk(opened, 0, {
      tool: 'pen',
      color: 'ff0000',
      picture: solidPng(4, 4, [200, 0, 0]),
      points: [M, 4 * M, 2 * M, 5 * M],
    })
    const flat = nodes(opened)
    expect(flat.map((n) => !!n.noGroup)).toEqual([false, false, false])
    const r = runTxn(opened, {
      ops: [
        {
          op: 'groupElements',
          target: { slide: 0 },
          els: opened.deck.slides[0]!.elements.map((e) => e.id),
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const group = nodes(opened)[0] as GroupRenderNode
    expect(group.children.map((c) => c.type)).toEqual(['shape', 'chart', 'picture'])
    const ink = group.children[2] as PictureRenderNode
    const was = flat[2] as PictureRenderNode
    expect(ink.ink).toEqual(was.ink)
    expect({ x: group.box.x + ink.box.x, y: group.box.y + ink.box.y }).toEqual({
      x: was.box.x,
      y: was.box.y,
    })
  })

  it('takes a 3D model: the member is the block it was on the slide', async () => {
    const opened = await openPptx(await createBlankPptx())
    addElement(opened.deck.slides[0]!, { kind: 'rect', offset: { x: 0, y: 0, cx: M, cy: M } })
    addModel3d(opened, 0, {
      bytes: new Uint8Array([1, 2, 3]),
      ext: 'glb',
      offset: { x: 2 * M, y: 0, cx: M, cy: M },
    })
    expect(nodes(opened).map((n) => !!n.noGroup)).toEqual([false, false])
    const block = opened.deck.slides[0]!.elements[1]!.anchor.originalXml
    const r = runTxn(opened, {
      ops: [
        {
          op: 'groupElements',
          target: { slide: 0 },
          els: opened.deck.slides[0]!.elements.map((e) => e.id),
        },
      ],
    })
    expect(r.applied).toBe(true)
    const [group] = opened.deck.slides[0]!.elements
    expect(group!.type).toBe('group')
    expect(group!.anchor.originalXml).toContain(block)
    const member = nodes(opened)[0] as GroupRenderNode
    expect(member.children.map((n) => n.type === 'picture' && !!n.model3d)).toEqual([false, true])
  })
})

describe('setChart on a chart inside a group', () => {
  it('edits the member where it is, in one step, and leaves the group around it', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = () => opened.deck.slides[0]!
    for (const x of [0, M]) addElement(slide(), { kind: 'rect', offset: { x, y: 0, cx: M, cy: M } })
    addChart(opened, 0, { kind: 'bar', ...DATA, offset: { x: 2 * M, y: 0, cx: 4 * M, cy: 3 * M } })
    const [a, b, chart] = slide().elements
    const inner = runTxn(opened, {
      ops: [{ op: 'groupElements', target: { slide: 0 }, els: [b!.id, chart!.id] }],
    }).records![0]!.created![0]!
    const outer = runTxn(opened, {
      ops: [{ op: 'groupElements', target: { slide: 0 }, els: [a!.id, inner] }],
    })
    // a group is not grouped again: the chart sits one group deep
    expect(outer.applied).toBe(false)
    const grp = slide().elements.find((e) => e.type === 'group') as GroupElement
    const member = grp.children.find((c) => c.type === 'chart')!
    const groupXml = grp.anchor.originalXml

    const top = runTxn(opened, {
      ops: [{ op: 'setChart', target: { slide: 0, el: member.id }, patch: { title: 'Sales' } }],
    })
    expect(top.applied).toBe(false)
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setChart',
          target: { slide: 0, el: member.id },
          group: grp.id,
          patch: { title: 'Sales', kind: 'line' },
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    expect(r.applied).toBe(true)
    const after = slide().elements.find((e) => e.type === 'group') as GroupElement
    expect(after.anchor.originalXml).toBe(groupXml)
    const again = await openPptx(await savePptx(opened))
    const g = again.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
    const edited = g.children.find((c) => c.type === 'chart') as ChartElement
    expect(edited.chart).toMatchObject({ kind: 'line', title: 'Sales' })
    expect(edited.transform).toEqual(member.transform)
    const drawn = (nodes(again)[1] as GroupRenderNode).children.find((c) => c.type === 'chart')
    expect((drawn as ChartRenderNode).appCreated).toBe(true)

    const wrong = runTxn(again, {
      ops: [
        {
          op: 'setChart',
          target: { slide: 0, el: g.children.find((c) => c.type === 'shape')!.id },
          group: g.id,
          patch: { title: 'x' },
        },
      ],
    })
    expect(wrong.applied).toBe(false)
    expect(wrong.failures![0]!.error).toContain('no chart')
  })
})
