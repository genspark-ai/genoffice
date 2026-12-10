/** Connectors glued to shapes inside groups follow every op that moves the shape or a group above it. */
import { describe, it, expect } from 'vitest'
import {
  appendRawElements,
  connectionSitePoints,
  findConnectionTarget,
  copyElementData,
  createBlankPptx,
  openPptx,
  savePptx,
  type OpenedPptx,
  type SlideElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/index'

const M = 1000000
const sp = (id: number, [x, y, cx, cy]: number[]) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr></p:sp>'
const grp = (id: number, xfrm: string, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${xfrm}</p:grpSpPr>${inner}</p:grpSp>`
const line = (id: number, glue: string, xfrm: string) =>
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="C${id}"/><p:cNvCxnSpPr>${glue}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>` +
  `<p:spPr>${xfrm}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>` +
  '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'

// G20 is shown at half the size of its child space: S21 is 1M x 1M at (1M,1M), S22 at (2M,2M)
const HALF =
  `<a:xfrm><a:off x="${M}" y="${M}"/><a:ext cx="${2 * M}" cy="${2 * M}"/>` +
  `<a:chOff x="0" y="0"/><a:chExt cx="${4 * M}" cy="${4 * M}"/></a:xfrm>`
const S21 = sp(21, [0, 0, 2 * M, 2 * M])
const S22 = sp(22, [2 * M, 2 * M, 2 * M, 2 * M])
const S30 = sp(30, [6 * M, M, M, M])
// right of S21 (2M,1.5M) to left of S30 (6M,1.5M)
const C40 = line(
  40,
  '<a:stCxn id="21" idx="3"/><a:endCxn id="30" idx="1"/>',
  `<a:xfrm><a:off x="${2 * M}" y="${1.5 * M}"/><a:ext cx="${4 * M}" cy="0"/></a:xfrm>`,
)
// bottom of S21 (1M,2M) to top of S22 (3M,2M) in the child space, inside the group
const C23 = line(
  23,
  '<a:stCxn id="21" idx="2"/><a:endCxn id="22" idx="0"/>',
  `<a:xfrm><a:off x="${M}" y="${2 * M}"/><a:ext cx="${2 * M}" cy="0"/></a:xfrm>`,
)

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
const box = (opened: OpenedPptx, name: string) => {
  const t = named(opened, name).transform
  return [t.offset.x, t.offset.y, t.offset.cx, t.offset.cy, !!t.flipH, !!t.flipV]
}
const run = (opened: OpenedPptx, ...ops: Array<Record<string, unknown>>) => {
  const r = runTxn(opened, { ops: ops as never })
  expect(r.failures).toBeUndefined()
  return r
}
const slideXml = async (opened: OpenedPptx): Promise<string> => {
  const again = await openPptx(await savePptx(opened))
  return again.archive.readText(again.deck.slides[0]!.path)!
}

describe('connectors follow shapes inside groups', () => {
  it('a moved, resized, turned or flipped group takes the connector end with it', async () => {
    const opened = await deck(grp(20, HALF, S21 + S22), S30, C40)
    const g = () => named(opened, 'G20').id
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: g() },
      box: { x: M, y: 3 * M, cx: 2 * M, cy: 2 * M },
    })
    expect(box(opened, 'C40')).toEqual([2 * M, 1.5 * M, 4 * M, 2 * M, false, true])
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: g() },
      box: { x: M, y: 3 * M, cx: 4 * M, cy: 2 * M },
    })
    expect(box(opened, 'C40')).toEqual([3 * M, 1.5 * M, 3 * M, 2 * M, false, true])
    run(opened, { op: 'flipElements', target: { slide: 0 }, els: [g()], axis: 'h' })
    // S21 is now the right half of the top row: its mirrored site is its left edge on the slide
    expect(box(opened, 'C40')).toEqual([3 * M, 1.5 * M, 3 * M, 2 * M, false, true])
    run(opened, { op: 'flipElements', target: { slide: 0 }, els: [g()], axis: 'v' })
    expect(box(opened, 'C40')).toEqual([3 * M, 1.5 * M, 3 * M, 3 * M, false, true])
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: g() },
      box: { x: M, y: 3 * M, cx: 4 * M, cy: 2 * M },
      rotDeg: 180,
    })
    expect(box(opened, 'C40')).toEqual([3 * M, 1.5 * M, 3 * M, 2 * M, false, true])
    expect(await slideXml(opened)).toContain(
      `<a:xfrm flipV="1"><a:off x="${3 * M}" y="${1.5 * M}"/><a:ext cx="${3 * M}" cy="${2 * M}"/></a:xfrm>`,
    )
  })

  it('a member moved inside its group takes the connector end with it, in one step', async () => {
    const opened = await deck(grp(20, HALF, S21 + S22), S30, C40)
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: named(opened, 'S21').id },
      group: named(opened, 'G20').id,
      box: { x: 0, y: 2 * M, cx: 2 * M, cy: 2 * M },
    })
    expect(box(opened, 'C40')).toEqual([2 * M, 1.5 * M, 4 * M, M, false, true])
  })

  it('a group moved and put back, then a member nudged by a little: the saved connector is on the site', async () => {
    const opened = await deck(grp(20, HALF, S21 + S22), S30, C40)
    const g = () => named(opened, 'G20').id
    const frame = { cx: 2 * M, cy: 2 * M }
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: g() },
      box: { x: 1.4 * M, y: 1.2 * M, ...frame },
    })
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: g() },
      box: { x: M, y: M, ...frame },
    })
    expect(box(opened, 'C40')).toEqual([2 * M, 1.5 * M, 4 * M, 0, false, false])
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: named(opened, 'S21').id },
      group: g(),
      box: { x: 0, y: 25400, cx: 2 * M, cy: 2 * M },
    })
    // 25400 in the child space is 12700 on the slide
    expect(box(opened, 'C40')).toEqual([2 * M, 1.5 * M, 4 * M, 12700, false, true])
    expect(await slideXml(opened)).toContain(
      `<a:xfrm flipV="1"><a:off x="${2 * M}" y="${1.5 * M}"/><a:ext cx="${4 * M}" cy="12700"/></a:xfrm>`,
    )
  })

  it('aligning shapes moves the connectors glued to them', async () => {
    const opened = await deck(
      S30,
      sp(31, [M, 3 * M, M, M]),
      line(
        41,
        '<a:stCxn id="31" idx="0"/>',
        `<a:xfrm><a:off x="${1.5 * M}" y="${2 * M}"/><a:ext cx="0" cy="${M}"/></a:xfrm>`,
      ),
    )
    run(opened, {
      op: 'alignElements',
      target: { slide: 0 },
      els: [named(opened, 'S30').id, named(opened, 'S31').id],
      mode: 'top',
    })
    expect(named(opened, 'S31').transform.offset.y).toBe(M)
    // top of S31 is now (1.5M,1M); the free end stays at (1.5M,3M)
    expect(box(opened, 'C41')).toEqual([1.5 * M, M, 0, 2 * M, false, false])
  })

  it('a connector inside the group keeps its bytes when the group moves, and follows a member', async () => {
    const opened = await deck(grp(20, HALF, S21 + S22 + C23), S30)
    const bytes = () => named(opened, 'G20').anchor.originalXml
    const before = bytes()
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: named(opened, 'G20').id },
      box: { x: 3 * M, y: 0, cx: M, cy: 3 * M },
      rotDeg: 30,
    })
    expect(box(opened, 'C23')).toEqual([M, 2 * M, 2 * M, 0, false, false])
    expect(bytes()).toContain(`<a:off x="${M}" y="${2 * M}"/><a:ext cx="${2 * M}" cy="0"/>`)
    expect(before).toContain(`<a:off x="${M}" y="${2 * M}"/><a:ext cx="${2 * M}" cy="0"/>`)
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: named(opened, 'S22').id },
      group: named(opened, 'G20').id,
      box: { x: 2 * M, y: 3 * M, cx: 2 * M, cy: 2 * M },
    })
    expect(box(opened, 'C23')).toEqual([M, 2 * M, 2 * M, M, false, false])
    expect(await slideXml(opened)).toContain(
      `<a:off x="${M}" y="${2 * M}"/><a:ext cx="${2 * M}" cy="${M}"/>`,
    )
  })

  it('deleting the shape unglues the end, on the slide and in a group', async () => {
    const opened = await deck(grp(20, HALF, S21 + S22 + C23), S30, C40)
    run(opened, { op: 'deleteElement', target: { slide: 0, el: named(opened, 'S30').id } })
    expect(named(opened, 'C40').connection).toEqual({ start: { id: 21, idx: 3 } })
    expect(box(opened, 'C40')).toEqual([2 * M, 1.5 * M, 4 * M, 0, false, false])
    run(opened, {
      op: 'deleteElement',
      target: { slide: 0, el: named(opened, 'S21').id },
      group: named(opened, 'G20').id,
    })
    expect(named(opened, 'C40').connection).toBeUndefined()
    expect(named(opened, 'C23').connection).toEqual({ end: { id: 22, idx: 0 } })
    expect(box(opened, 'C40')).toEqual([2 * M, 1.5 * M, 4 * M, 0, false, false])
    expect(box(opened, 'C23')).toEqual([M, 2 * M, 2 * M, 0, false, false])
    const xml = await slideXml(opened)
    expect(xml).not.toContain('stCxn')
    expect(xml.match(/<a:endCxn\b[^>]*>/g)).toEqual(['<a:endCxn id="22" idx="0"/>'])
  })

  it('hiding a shape keeps its connectors glued and where they are', async () => {
    const opened = await deck(grp(20, HALF, S21 + S22 + C23), S30, C40)
    run(opened, {
      op: 'setElementHidden',
      target: { slide: 0, el: named(opened, 'S30').id },
      hidden: true,
    })
    run(opened, {
      op: 'setElementHidden',
      target: { slide: 0, el: '21' },
      group: named(opened, 'G20').id,
      hidden: true,
    })
    expect(named(opened, 'C40').connection).toEqual({
      start: { id: 21, idx: 3 },
      end: { id: 30, idx: 1 },
    })
    expect(box(opened, 'C40')).toEqual([2 * M, 1.5 * M, 4 * M, 0, false, false])
    expect(named(opened, 'C23').connection).toEqual({
      start: { id: 21, idx: 2 },
      end: { id: 22, idx: 0 },
    })
  })

  it('Merge Shapes unglues the ends of the shapes it consumes', async () => {
    const opened = await deck(
      sp(31, [0, 0, 2 * M, 2 * M]),
      sp(32, [M, M, 2 * M, 2 * M]),
      S30,
      line(
        41,
        '<a:stCxn id="32" idx="3"/><a:endCxn id="30" idx="1"/>',
        `<a:xfrm flipV="1"><a:off x="${3 * M}" y="${1.5 * M}"/><a:ext cx="${3 * M}" cy="${0.5 * M}"/></a:xfrm>`,
      ),
    )
    run(opened, {
      op: 'mergeShapes',
      target: { slide: 0 },
      ids: [named(opened, 'S31').id, named(opened, 'S32').id],
      mode: 'union',
    })
    expect(named(opened, 'C41').connection).toEqual({ end: { id: 30, idx: 1 } })
    expect(box(opened, 'C41')).toEqual([3 * M, 1.5 * M, 3 * M, 0.5 * M, false, true])
  })

  it('Change Shape unglues the connectors of the shape, on the slide and in a group; they stay where they are', async () => {
    const opened = await deck(grp(20, HALF, S21 + S22 + C23), S30, C40)
    run(opened, {
      op: 'setShapeGeometry',
      target: { slide: 0, el: named(opened, 'S30').id },
      prst: 'triangle',
    })
    expect(named(opened, 'C40').connection).toEqual({ start: { id: 21, idx: 3 } })
    run(opened, {
      op: 'setShapeGeometry',
      target: { slide: 0, el: named(opened, 'S21').id },
      group: named(opened, 'G20').id,
      prst: 'ellipse',
    })
    expect(named(opened, 'C40').connection).toBeUndefined()
    expect(named(opened, 'C23').connection).toEqual({ end: { id: 22, idx: 0 } })
    expect(box(opened, 'C40')).toEqual([2 * M, 1.5 * M, 4 * M, 0, false, false])
    expect(box(opened, 'C23')).toEqual([M, 2 * M, 2 * M, 0, false, false])
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: named(opened, 'S30').id },
      box: { x: 7 * M, y: 3 * M, cx: M, cy: M },
    })
    expect(box(opened, 'C40')).toEqual([2 * M, 1.5 * M, 4 * M, 0, false, false])
    const xml = await slideXml(opened)
    expect(xml).not.toContain('stCxn')
    expect(xml.match(/<a:endCxn\b[^>]*>/g)).toEqual(['<a:endCxn id="22" idx="0"/>'])
  })

  it('a member connector glued to a shape outside its group moves with the group and stays glued', async () => {
    // right of S21 to left of S30, which is at (10M,1M) in the child space
    const out = line(
      24,
      '<a:stCxn id="21" idx="3"/><a:endCxn id="30" idx="1"/>',
      `<a:xfrm><a:off x="${2 * M}" y="${M}"/><a:ext cx="${8 * M}" cy="0"/></a:xfrm>`,
    )
    const opened = await deck(grp(20, HALF, S21 + S22 + out), S30)
    const bytes = named(opened, 'C24').anchor.originalXml
    run(opened, {
      op: 'setTransform',
      target: { slide: 0, el: named(opened, 'G20').id },
      box: { x: M, y: 3 * M, cx: 2 * M, cy: 2 * M },
    })
    expect(named(opened, 'C24').anchor.originalXml).toBe(bytes)
    expect(named(opened, 'C24').connection).toEqual({
      start: { id: 21, idx: 3 },
      end: { id: 30, idx: 1 },
    })
    expect(await slideXml(opened)).toContain(
      '<a:stCxn id="21" idx="3"/><a:endCxn id="30" idx="1"/>',
    )
  })

  it('ungrouping leaves glued connectors where they are, still glued', async () => {
    const opened = await deck(grp(20, HALF, S21 + S22 + C23), S30, C40)
    run(opened, { op: 'ungroupElement', target: { slide: 0, el: named(opened, 'G20').id } })
    expect(box(opened, 'C40')).toEqual([2 * M, 1.5 * M, 4 * M, 0, false, false])
    expect(named(opened, 'C40').connection).toEqual({
      start: { id: 21, idx: 3 },
      end: { id: 30, idx: 1 },
    })
    expect(named(opened, 'C23').connection).toEqual({
      start: { id: 21, idx: 2 },
      end: { id: 22, idx: 0 },
    })
    expect(box(opened, 'C23')).toEqual([1.5 * M, 2 * M, M, 0, false, false])
  })

  it('a copy of a group is glued within itself, and a connector copied alone is not glued', async () => {
    const opened = await deck(grp(20, HALF, S21 + S22 + C23), S30, C40)
    const slide = () => opened.deck.slides[0]!
    const items = [
      copyElementData(opened, slide(), named(opened, 'G20')),
      copyElementData(opened, slide(), named(opened, 'C40')),
    ]
    run(opened, { op: 'pasteElements', target: { slide: 0 }, items, dx: 0, dy: 3 * M })
    const copy = slide().elements.filter((e) => e.type === 'group')[1]!
    const glue = /<a:stCxn id="(\d+)" idx="2"\/><a:endCxn id="(\d+)" idx="0"\/>/.exec(
      copy.anchor.originalXml,
    )!
    const ids = [...copy.anchor.originalXml.matchAll(/<p:cNvPr id="(\d+)" name="S2[12]"/g)].map(
      (m) => m[1],
    )
    expect([glue[1], glue[2]]).toEqual(ids)
    expect(ids).not.toContain('21')
    const lone = slide().elements.filter((e) => e.name === 'C40')[1]!
    // its start was copied along and is glued to the copy; S30 was not
    expect(lone.connection).toEqual({ start: { id: Number(ids[0]), idx: 3 } })
  })
  it('each of two copies of a group is glued within itself, single-quoted glue included', async () => {
    const quoted = C23.replace('<a:stCxn id="21" idx="2"/>', "<a:stCxn id='21' idx='2'/>")
    const opened = await deck(grp(20, HALF, S21 + S22 + quoted))
    const slide = () => opened.deck.slides[0]!
    const item = copyElementData(opened, slide(), named(opened, 'G20'))
    run(opened, { op: 'pasteElements', target: { slide: 0 }, items: [item, item], dx: 0, dy: M })
    const copies = slide()
      .elements.filter((e) => e.type === 'group')
      .slice(1)
    expect(copies).toHaveLength(2)
    for (const copy of copies) {
      const xml = copy.anchor.originalXml
      const id = (name: string) => new RegExp(`<p:cNvPr id="(\\d+)" name="${name}"`).exec(xml)![1]
      expect(xml).toContain(`<a:stCxn id="${id('S21')}" idx='2'/>`)
      expect(xml).toContain(`<a:endCxn id="${id('S22')}" idx="0"/>`)
    }
  })
  // what Reroute writes is an index into the shape's own site list; the follow must read the same list
  describe('after Reroute Connectors', () => {
    const preset = (id: number, prst: string, [x, y, cx, cy]: number[]) =>
      sp(id, [x, y, cx, cy]).replace('prst="rect"', `prst="${prst}"`)
    const loose = (id: number, target: number, [x, y]: number[]) =>
      line(
        id,
        `<a:stCxn id="${target}" idx="0"/>`,
        `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${M}" cy="${M}"/></a:xfrm>`,
      )
    const site = (opened: OpenedPptx, spid: number, idx: number) => {
      const p = connectionSitePoints(findConnectionTarget(opened.deck.slides[0]!, spid)!)[idx]!
      return [Math.round(p.x), Math.round(p.y)]
    }
    const start = (opened: OpenedPptx, name: string) => {
      const t = named(opened, name).transform
      const o = t.offset
      return [t.flipH ? o.x + o.cx : o.x, t.flipV ? o.y + o.cy : o.y]
    }
    const reroute = (opened: OpenedPptx, name: string) =>
      run(opened, { op: 'rerouteConnectors', target: { slide: 0, el: named(opened, name).id } })

    for (const prst of ['triangle', 'snip1Rect', 'wedgeRectCallout', 'parallelogram']) {
      it(`a ${prst} moved after a reroute keeps the connector on the site it was rerouted to`, async () => {
        // the free end sits below and right of the shape, so the nearest site is not its top
        const opened = await deck(
          preset(31, prst, [M, M, 2 * M, 2 * M]),
          loose(41, 31, [3.2 * M, 2.9 * M]),
        )
        const midpoints = [
          [2 * M, M],
          [M, 2 * M],
          [2 * M, 3 * M],
          [3 * M, 2 * M],
        ]
        reroute(opened, 'C41')
        const idx = named(opened, 'C41').connection!.start!.idx
        expect(start(opened, 'C41')).toEqual(site(opened, 31, idx))
        const table = connectionSitePoints(findConnectionTarget(opened.deck.slides[0]!, 31)!)
        expect(table.map((p) => [Math.round(p.x), Math.round(p.y)])).not.toEqual(midpoints)
        const [x, y] = start(opened, 'C41') as [number, number]
        run(opened, {
          op: 'setTransform',
          target: { slide: 0, el: named(opened, 'S31').id },
          box: { x: M + 500000, y: M - 300000, cx: 2 * M, cy: 2 * M },
        })
        expect(named(opened, 'C41').connection!.start!.idx).toBe(idx)
        expect(start(opened, 'C41')).toEqual([x + 500000, y - 300000])
        expect(start(opened, 'C41')).toEqual(site(opened, 31, idx))
      })
    }

    it('a callout inside a turned group keeps its rerouted site when the group moves and turns', async () => {
      const turned =
        `<a:xfrm rot="5400000"><a:off x="${M}" y="${M}"/><a:ext cx="${2 * M}" cy="${2 * M}"/>` +
        `<a:chOff x="0" y="0"/><a:chExt cx="${4 * M}" cy="${4 * M}"/></a:xfrm>`
      const opened = await deck(
        grp(20, turned, preset(21, 'wedgeRectCallout', [0, 0, 2 * M, 2 * M]) + S22),
        loose(41, 21, [3.5 * M, 0.2 * M]),
      )
      reroute(opened, 'C41')
      const idx = named(opened, 'C41').connection!.start!.idx
      expect(start(opened, 'C41')).toEqual(site(opened, 21, idx))
      const [x, y] = start(opened, 'C41') as [number, number]
      const g = () => named(opened, 'G20').id
      run(opened, {
        op: 'setTransform',
        target: { slide: 0, el: g() },
        box: { x: 2 * M, y: 1.5 * M, cx: 2 * M, cy: 2 * M },
        rotDeg: 90,
      })
      expect(start(opened, 'C41')).toEqual([x + M, y + 0.5 * M])
      run(opened, {
        op: 'setTransform',
        target: { slide: 0, el: g() },
        box: { x: 2 * M, y: 1.5 * M, cx: 3 * M, cy: 2 * M },
        rotDeg: 200,
      })
      run(opened, { op: 'flipElements', target: { slide: 0 }, els: [g()], axis: 'v' })
      expect(named(opened, 'C41').connection!.start!.idx).toBe(idx)
      expect(start(opened, 'C41')).toEqual(site(opened, 21, idx))
      expect(start(opened, 'C41')).not.toEqual([x + M, y + 0.5 * M])
    })
  })
})
