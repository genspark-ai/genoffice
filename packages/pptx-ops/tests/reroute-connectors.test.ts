import { describe, it, expect } from 'vitest'
import {
  addElement,
  createBlankPptx,
  openPptx,
  savePptx,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const M = 1_000_000

async function sideBySide() {
  const opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  const left = addElement(slide, { kind: 'rect', offset: { x: 0, y: M, cx: M, cy: M } })
  const right = addElement(slide, { kind: 'rect', offset: { x: 3 * M, y: M, cx: M, cy: M } })
  const r = runTxn(opened, {
    ops: [
      {
        op: 'addConnector',
        target: { slide: 0 },
        from: left.id,
        to: right.id,
        fromSide: 'top',
        toSide: 'top',
      },
    ],
  })
  expect(r.applied).toBe(true)
  return { opened, left: left.id, right: right.id, cxn: r.records![0]!.created![0]! }
}

const find = (opened: OpenedPptx, id: string) =>
  opened.deck.slides[0]!.elements.find((e) => e.id === id)!

const reroute = (opened: OpenedPptx, el: string) =>
  runTxn(opened, { ops: [{ op: 'rerouteConnectors', target: { slide: 0, el } }] })

describe('rerouteConnectors', () => {
  it('moves both ends to the closest pair of sites', async () => {
    const { opened, cxn } = await sideBySide()
    expect(find(opened, cxn).connection).toMatchObject({ start: { idx: 0 }, end: { idx: 0 } })
    const r = reroute(opened, cxn)
    expect(r.failures ?? []).toEqual([])
    const el = find(opened, cxn)
    expect(el.connection).toMatchObject({ start: { idx: 3 }, end: { idx: 1 } })
    expect(el.transform).toMatchObject({
      offset: { x: M, y: 1.5 * M, cx: 2 * M, cy: 0 },
      flipH: false,
      flipV: false,
    })
    expect(r.records![0]!.after).toMatchObject({ startIdx: 3, endIdx: 1, changed: true })

    const reopened = await openPptx(await savePptx(opened))
    const xml = reopened.archive.readText(reopened.deck.slides[0]!.path)!
    expect(xml).toMatch(/<a:stCxn id="\d+" idx="3"\/><a:endCxn id="\d+" idx="1"\/>/)
  })

  it('flips the sites after a shape moves to the other side', async () => {
    const { opened, left, cxn } = await sideBySide()
    expect(reroute(opened, cxn).applied).toBe(true)
    const moved = runTxn(opened, {
      ops: [
        {
          op: 'setTransform',
          target: { slide: 0, el: left },
          box: { x: 6 * M, y: M, cx: M, cy: M },
        },
        { op: 'rerouteConnectors', target: { slide: 0, el: cxn } },
      ],
    })
    expect(moved.failures ?? []).toEqual([])
    const el = find(opened, cxn)
    expect(el.connection).toMatchObject({ start: { idx: 1 }, end: { idx: 3 } })
    expect(el.transform).toMatchObject({
      offset: { x: 4 * M, y: 1.5 * M, cx: 2 * M, cy: 0 },
      flipH: true,
    })
  })

  it('changes nothing when the connector already uses the best sites', async () => {
    const { opened, cxn } = await sideBySide()
    expect(reroute(opened, cxn).applied).toBe(true)
    const xml = find(opened, cxn).anchor.originalXml
    const r = reroute(opened, cxn)
    expect(r.applied).toBe(true)
    expect(r.records![0]!.after).toMatchObject({ changed: false })
    expect(find(opened, cxn).anchor.originalXml).toBe(xml)
  })

  it('keeps a free end in place and picks the nearest site for the attached one', async () => {
    const { opened, left, cxn } = await sideBySide()
    const free = { x: 0.5 * M, y: 5 * M }
    const detach = runTxn(opened, {
      ops: [
        {
          op: 'setConnectorEndpoints',
          target: { slide: 0, el: cxn },
          p1: { x: 0.5 * M, y: M },
          p2: free,
          start: { targetId: left, idx: 0 },
          end: null,
        },
      ],
    })
    expect(detach.applied).toBe(true)
    expect(reroute(opened, cxn).applied).toBe(true)
    const el = find(opened, cxn)
    expect(el.connection).toEqual({ start: { id: expect.any(Number), idx: 2 } })
    expect(el.transform.offset).toEqual({ x: 0.5 * M, y: 2 * M, cx: 0, cy: 3 * M })
  })

  it('follows the rotation of the attached shape', async () => {
    const { opened, left, cxn } = await sideBySide()
    find(opened, left).transform.rot = 90 * 60000
    expect(reroute(opened, cxn).applied).toBe(true)
    // rotated a quarter turn clockwise, the top site faces right
    expect(find(opened, cxn).connection).toMatchObject({ start: { idx: 0 }, end: { idx: 1 } })
  })

  it('rejects an unattached connector and non-connectors', async () => {
    const { opened, left, cxn } = await sideBySide()
    const slide = opened.deck.slides[0]!
    const loose = addElement(slide, {
      kind: 'lineArrow',
      offset: { x: 0, y: 4 * M, cx: M, cy: M },
    })
    const r = reroute(opened, loose.id)
    expect(r.applied).toBe(false)
    expect(r.failures![0]!.error).toMatch(/not connected to any shape/)
    const shape = reroute(opened, left)
    expect(shape.applied).toBe(false)
    expect(shape.failures![0]!.error).toMatch(/not a connector/)

    // both attached shapes gone: the stale ids count as not attached
    const gone = runTxn(opened, {
      ops: [{ op: 'deleteElement', target: { slide: 0, el: left } }],
    })
    expect(gone.applied).toBe(true)
    const half = reroute(opened, cxn)
    expect(half.applied).toBe(true)
    expect(find(opened, cxn).connection?.end).toMatchObject({ idx: 1 })
  })
})
