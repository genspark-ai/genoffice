/** Reroute Connectors on a connector that is a member of a turned or flipped group. */
import { describe, it, expect } from 'vitest'
import {
  appendRawElements,
  connectionSitePoints,
  createBlankPptx,
  findConnectionTarget,
  openPptx,
  savePptx,
  type GroupElement,
  type OpenedPptx,
  type SlideElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/index'

const IN = 914400
const sp = (id: number, name: string, [x, y, cx, cy]: number[]) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x * IN}" y="${y * IN}"/><a:ext cx="${cx * IN}" cy="${cy * IN}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr></p:sp>'
// an elbow from the top of A (idx 0) to the bottom of B (idx 2)
const K =
  '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="50" name="K"/><p:cNvCxnSpPr><a:stCxn id="10" idx="0"/><a:endCxn id="11" idx="2"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>' +
  `<p:spPr><a:xfrm><a:off x="${1.75 * IN}" y="${IN}"/><a:ext cx="${3 * IN}" cy="${3 * IN}"/></a:xfrm>` +
  '<a:prstGeom prst="bentConnector3"><a:avLst/></a:prstGeom><a:ln w="28575"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'
const MEMBERS = sp(10, 'A', [1, 1, 1.5, 1]) + sp(11, 'B', [4, 3, 1.5, 1]) + K
const group = (attrs: string, inner = MEMBERS, name = 'G') =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="30" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr><a:xfrm${attrs}><a:off x="${IN}" y="${IN}"/><a:ext cx="${4.5 * IN}" cy="${3 * IN}"/>` +
  `<a:chOff x="${IN}" y="${IN}"/><a:chExt cx="${4.5 * IN}" cy="${3 * IN}"/></a:xfrm></p:grpSpPr>${inner}</p:grpSp>`

async function deck(...xmls: string[]): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  opened.deck.slides[0]!.elements = []
  appendRawElements(opened, 0, xmls)
  return opened
}
const named = (opened: OpenedPptx, name: string): SlideElement => {
  const walk = (els: SlideElement[]): SlideElement | undefined => {
    for (const el of els) {
      if (el.name === name) return el
      const below = el.type === 'group' ? walk(el.children) : undefined
      if (below) return below
    }
    return undefined
  }
  return walk(opened.deck.slides[0]!.elements)!
}
const reroute = (opened: OpenedPptx) =>
  runTxn(opened, {
    ops: [
      {
        op: 'rerouteConnectors',
        target: { slide: 0, el: named(opened, 'K').id },
        group: named(opened, 'G').id,
      },
    ] as never,
  })

/** The two ends of K on the slide: its frame's diagonal, through the group it sits in. */
function endsOnSlide(opened: OpenedPptx): number[][] {
  const g = named(opened, 'G') as GroupElement
  const t = named(opened, 'K').transform
  const o = t.offset
  expect(t.rot).toBe(0)
  const ends = [
    [t.flipH ? o.x + o.cx : o.x, t.flipV ? o.y + o.cy : o.y],
    [t.flipH ? o.x : o.x + o.cx, t.flipV ? o.y : o.y + o.cy],
  ]
  const go = g.transform.offset
  const ch = g.childOffset!
  const a = ((g.transform.rot / 60000) * Math.PI) / 180
  return ends.map(([x, y]) => {
    const u = (x! - ch.x) / ch.cx
    const v = (y! - ch.y) / ch.cy
    const dx = ((g.transform.flipH ? 1 - u : u) - 0.5) * go.cx
    const dy = ((g.transform.flipV ? 1 - v : v) - 0.5) * go.cy
    return [
      go.x + go.cx / 2 + dx * Math.cos(a) - dy * Math.sin(a),
      go.y + go.cy / 2 + dx * Math.sin(a) + dy * Math.cos(a),
    ]
  })
}
const site = (opened: OpenedPptx, spid: number, idx: number) => {
  const p = connectionSitePoints(findConnectionTarget(opened.deck.slides[0]!, spid)!)[idx]!
  return [p.x, p.y]
}
const close = (got: number[], want: number[]) => {
  expect(Math.abs(got[0]! - want[0]!)).toBeLessThan(1)
  expect(Math.abs(got[1]! - want[1]!)).toBeLessThan(1)
}

describe('Reroute Connectors on a member of a group', () => {
  for (const [what, attrs] of [
    ['turned 30 degrees', ' rot="1800000"'],
    ['flipped horizontally', ' flipH="1"'],
    ['flipped vertically', ' flipV="1"'],
    ['as it is', ''],
  ] as const) {
    it(`in a group ${what}: the nearest pair in the group's own space, and a frame that lands on it`, async () => {
      const opened = await deck(group(attrs))
      const r = reroute(opened)
      expect(r.failures).toBeUndefined()
      const k = named(opened, 'K')
      // A right, B left: the pair PowerPoint picks in all three groups
      expect(k.connection).toEqual({ start: { id: 10, idx: 3 }, end: { id: 11, idx: 1 } })
      // the frame PowerPoint writes where its own result stays on the shapes
      expect(k.transform).toMatchObject({
        offset: { x: 2.5 * IN, y: 1.5 * IN, cx: 1.5 * IN, cy: 2 * IN },
        rot: 0,
        flipH: false,
        flipV: false,
      })
      const [p1, p2] = endsOnSlide(opened)
      close(p1!, site(opened, 10, 3))
      close(p2!, site(opened, 11, 1))
      // the group and the shapes are where they were
      const g = named(opened, 'G') as GroupElement
      expect(g.transform.offset).toEqual({ x: IN, y: IN, cx: 4.5 * IN, cy: 3 * IN })
      expect(g.childOffset).toEqual({ x: IN, y: IN, cx: 4.5 * IN, cy: 3 * IN })

      const again = await openPptx(await savePptx(opened))
      const xml = again.archive.readText(again.deck.slides[0]!.path)!
      expect(xml).toContain('<a:stCxn id="10" idx="3"/><a:endCxn id="11" idx="1"/>')
      expect(xml).toContain(
        `<a:xfrm><a:off x="${2.5 * IN}" y="${1.5 * IN}"/><a:ext cx="${1.5 * IN}" cy="${2 * IN}"/></a:xfrm><a:prstGeom prst="bentConnector3">`,
      )
      expect(xml).toContain(`<a:xfrm${attrs}><a:off x="${IN}" y="${IN}"/>`)
      const [q1, q2] = endsOnSlide(again)
      close(q1!, site(again, 10, 3))
      close(q2!, site(again, 11, 1))
      // nothing left to do the second time
      expect(reroute(again).records![0]!.after).toMatchObject({ changed: false })
    })
  }

  it('through a group inside the group, and one Undo-sized record', async () => {
    const inner =
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="31" name="Inner"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      `<p:grpSpPr><a:xfrm flipH="1"><a:off x="${IN}" y="${IN}"/><a:ext cx="${4.5 * IN}" cy="${3 * IN}"/>` +
      `<a:chOff x="${IN}" y="${IN}"/><a:chExt cx="${4.5 * IN}" cy="${3 * IN}"/></a:xfrm></p:grpSpPr>${MEMBERS}</p:grpSp>`
    const opened = await deck(group(' rot="1800000"', inner))
    const r = reroute(opened)
    expect(r.failures).toBeUndefined()
    expect(r.records![0]!.after).toMatchObject({ startIdx: 3, endIdx: 1, changed: true })
    expect(named(opened, 'K').transform.offset).toEqual({
      x: 2.5 * IN,
      y: 1.5 * IN,
      cx: 1.5 * IN,
      cy: 2 * IN,
    })
  })

  for (const attrs of [' flipV="1"', ' rot="1800000"']) {
    it(`a member connector glued to a shape outside the group${attrs} ends on that shape`, async () => {
      const kin = K.replace('<a:endCxn id="11" idx="2"/>', '<a:endCxn id="20" idx="0"/>')
      const members = sp(10, 'A', [1, 1, 1.5, 1]) + sp(11, 'B', [4, 3, 1.5, 1]) + kin
      const opened = await deck(group(attrs, members), sp(20, 'S', [7, 1, 1.5, 1]))
      const sites = (spid: number) => [0, 1, 2, 3].map((idx) => site(opened, spid, idx))
      const was = [sites(10), sites(11)]
      expect(reroute(opened).failures).toBeUndefined()
      const k = named(opened, 'K')
      // the nearest pair on the slide, compared in the group's space
      let best = [0, 0, Infinity]
      for (const [i, a] of sites(10).entries())
        for (const [j, b] of sites(20).entries()) {
          const d = Math.hypot(a[0]! - b[0]!, a[1]! - b[1]!)
          if (d < best[2]! - 1) best = [i, j, d]
        }
      expect([k.connection!.start!.idx, k.connection!.end!.idx]).toEqual(best.slice(0, 2))
      const [p1, p2] = endsOnSlide(opened)
      close(p1!, site(opened, 10, best[0]!))
      close(p2!, site(opened, 20, best[1]!))
      // the group's frame is drawn round the longer connector; its shapes stay where they were
      sites(10).forEach((p, i) => close(p, was[0]![i]!))
      sites(11).forEach((p, i) => close(p, was[1]![i]!))
    })
  }

  it('refuses a member that is not a connector', async () => {
    const opened = await deck(group(''))
    const r = runTxn(opened, {
      ops: [
        {
          op: 'rerouteConnectors',
          target: { slide: 0, el: named(opened, 'A').id },
          group: named(opened, 'G').id,
        },
      ] as never,
    })
    expect(r.failures?.[0]?.message ?? JSON.stringify(r)).toContain('is not a connector')
  })
})
