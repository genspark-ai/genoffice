/** Connector attachment parsing + endpoint follow after a connected shape moves. */
import { describe, it, expect } from 'vitest'
import { parseSlide } from '../src/parse'
import { connectorGlue, followConnectors, updateConnectorsForMoved } from '../src/index'
import type { GroupElement, Slide, SlideElement } from '../src/types'

const SP = (id: number, x: number, y: number) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1000" cy="600"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>'

const CXN =
  '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="9" name="C"/>' +
  '<p:cNvCxnSpPr><a:stCxn id="2" idx="3"/><a:endCxn id="3" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>' +
  '<p:spPr><a:xfrm><a:off x="1000" y="300"/><a:ext cx="1000" cy="0"/></a:xfrm>' +
  '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>'

const slideXml =
  '<?xml version="1.0"?><p:sld xmlns:p="p" xmlns:a="a"><p:cSld><p:spTree>' +
  `<p:nvGrpSpPr/><p:grpSpPr/>${SP(2, 0, 0)}${SP(3, 2000, 0)}${CXN}</p:spTree></p:cSld></p:sld>`

describe('connector following', () => {
  it('parses stCxn/endCxn attachment relations', () => {
    const slide = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml, ctx: {} })
    const cxn = slide.elements.find((e) => e.connection)!
    expect(cxn.connection).toEqual({ start: { id: 2, idx: 3 }, end: { id: 3, idx: 1 } })
  })

  it('endpoints reflow after a connected shape moves (idx 3=right-edge midpoint → idx 1=left-edge midpoint)', () => {
    const slide = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml, ctx: {} })
    const s3 = slide.elements.find((e) => e.name === 'S3')!
    // Move S3 to (4000, 2000)
    s3.transform.offset = { x: 4000, y: 2000, cx: 1000, cy: 600 }
    const n = updateConnectorsForMoved(slide, [s3.id])
    expect(n).toBe(1)
    const cxn = slide.elements.find((e) => e.connection)!
    // Start = midpoint of S2's right edge (1000, 300); end = midpoint of S3's left edge (4000, 2300)
    expect(cxn.transform.offset).toEqual({ x: 1000, y: 300, cx: 3000, cy: 2000 })
    expect(cxn.transform.flipH).toBe(false)
    expect(cxn.transform.flipV).toBe(false)
    expect(cxn.dirtyTransform).toBe(true)
  })

  it('flip expresses direction when the target moves above-left of the start', () => {
    const slide = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml, ctx: {} })
    const s3 = slide.elements.find((e) => e.name === 'S3')!
    s3.transform.offset = { x: -3000, y: -2000, cx: 1000, cy: 600 }
    updateConnectorsForMoved(slide, [s3.id])
    const cxn = slide.elements.find((e) => e.connection)!
    expect(cxn.transform.flipH).toBe(true)
    expect(cxn.transform.flipV).toBe(true)
  })

  it('a rotated target snaps to the rotated side (90deg rect: left midpoint lands on the visual top)', () => {
    const slide = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml, ctx: {} })
    const s3 = slide.elements.find((e) => e.name === 'S3')!
    s3.transform.offset = { x: 4000, y: 2000, cx: 1000, cy: 600 }
    s3.transform.rot = 90 * 60000
    updateConnectorsForMoved(slide, [s3.id])
    const cxn = slide.elements.find((e) => e.connection)!
    // centre (4500, 2300); left midpoint offset (-500, 0) rotates to (0, -500)
    expect(cxn.transform.offset).toEqual({ x: 1000, y: 300, cx: 3500, cy: 1500 })
    expect(cxn.transform.flipH).toBe(false)
    expect(cxn.transform.flipV).toBe(false)
  })

  it('flipH on the target mirrors the site to the opposite edge', () => {
    const slide = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml, ctx: {} })
    const s3 = slide.elements.find((e) => e.name === 'S3')!
    s3.transform.offset = { x: 4000, y: 2000, cx: 1000, cy: 600 }
    s3.transform.flipH = true
    updateConnectorsForMoved(slide, [s3.id])
    const cxn = slide.elements.find((e) => e.connection)!
    // idx 1 (left) mirrored → right edge midpoint (5000, 2300)
    expect(cxn.transform.offset).toEqual({ x: 1000, y: 300, cx: 4000, cy: 2000 })
  })

  it('moving an unattached element does not affect connectors', () => {
    const slide = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml, ctx: {} })
    const cxnBefore = JSON.stringify(slide.elements.find((e) => e.connection)!.transform)
    expect(updateConnectorsForMoved(slide, ['nonexistent'])).toBe(0)
    expect(JSON.stringify(slide.elements.find((e) => e.connection)!.transform)).toBe(cxnBefore)
  })
})

const BOX = (id: number, [x, y, cx, cy]: number[]) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>'
const GRP = (id: number, xfrm: string, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${xfrm}</p:grpSpPr>${inner}</p:grpSp>`
const LINE = (id: number, glue: string, xfrm: string) =>
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="C${id}"/><p:cNvCxnSpPr>${glue}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>` +
  `<p:spPr>${xfrm}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`
const SLIDE = (body: string): Slide =>
  parseSlide({
    path: 'ppt/slides/slide1.xml',
    slideXml:
      '<?xml version="1.0"?><p:sld xmlns:p="p" xmlns:a="a"><p:cSld><p:spTree>' +
      `<p:nvGrpSpPr/><p:grpSpPr/>${body}</p:spTree></p:cSld></p:sld>`,
    ctx: {},
  })

// G10 is shown at half the size of its child space: S11 is 500x300 at (1000,1000) on the slide
const HALF = (attrs = '', x = 1000, y = 1000) =>
  `<a:xfrm${attrs}><a:off x="${x}" y="${y}"/><a:ext cx="2000" cy="1000"/>` +
  '<a:chOff x="0" y="0"/><a:chExt cx="4000" cy="2000"/></a:xfrm>'
const S11 = BOX(11, [0, 0, 1000, 600])
const S12 = BOX(12, [3000, 1400, 1000, 600])
const S2 = BOX(2, [5000, 0, 1000, 600])
// right of S11 (1500,1150) to left of S2 (5000,300)
const C9 = LINE(
  9,
  '<a:stCxn id="11" idx="3"/><a:endCxn id="2" idx="1"/>',
  '<a:xfrm flipV="1"><a:off x="1500" y="300"/><a:ext cx="3500" cy="850"/></a:xfrm>',
)
// the same two shapes joined from inside the group, in its child space
const C15 = LINE(
  15,
  '<a:stCxn id="11" idx="3"/><a:endCxn id="2" idx="1"/>',
  '<a:xfrm flipV="1"><a:off x="1000" y="-1400"/><a:ext cx="7000" cy="1700"/></a:xfrm>',
)

const named = (slide: Slide, name: string): SlideElement => {
  const walk = (els: SlideElement[]): SlideElement | undefined => {
    for (const el of els) {
      if (el.name === name) return el
      const below = el.type === 'group' ? walk(el.children) : undefined
      if (below) return below
    }
    return undefined
  }
  return walk(slide.elements)!
}
const box = (el: SlideElement) => {
  const t = el.transform
  return [t.offset.x, t.offset.y, t.offset.cx, t.offset.cy, !!t.flipH, !!t.flipV]
}

describe('connectors glued to shapes inside groups', () => {
  const edit = (body: string, change: (slide: Slide) => void) => {
    const slide = SLIDE(body)
    const glue = connectorGlue(slide)
    change(slide)
    return { slide, changed: followConnectors(slide, glue) }
  }
  const TOP = GRP(10, HALF(), S11 + S12) + S2 + C9

  it('a member moved inside its group takes the end with it', () => {
    const { slide } = edit(TOP, (s) => {
      named(s, 'S11').transform.offset = { x: 0, y: 1000, cx: 1000, cy: 600 }
    })
    expect(box(named(slide, 'C9'))).toEqual([1500, 300, 3500, 1350, false, true])
    expect(named(slide, 'C9').dirtyTransform).toBe(true)
  })

  it('a moved group takes the ends glued to its members', () => {
    const { slide } = edit(TOP, (s) => {
      named(s, 'G10').transform.offset = { x: 1000, y: 3000, cx: 2000, cy: 1000 }
    })
    expect(box(named(slide, 'C9'))).toEqual([1500, 300, 3500, 2850, false, true])
  })

  it('a resized group scales the site with its members', () => {
    const { slide } = edit(TOP, (s) => {
      named(s, 'G10').transform.offset = { x: 1000, y: 1000, cx: 4000, cy: 2000 }
    })
    expect(box(named(slide, 'C9'))).toEqual([2000, 300, 3000, 1000, false, true])
  })

  it('a turned group turns the site about its centre', () => {
    const { slide } = edit(TOP, (s) => {
      named(s, 'G10').transform.rot = 5400000
    })
    // (1500,1150) is (-500,-350) from the centre (2000,1500): a quarter turn makes it (350,-500)
    expect(box(named(slide, 'C9'))).toEqual([2350, 300, 2650, 700, false, true])
  })

  it('a flipped group mirrors the site', () => {
    const { slide } = edit(TOP, (s) => {
      named(s, 'G10').transform.flipH = true
    })
    expect(box(named(slide, 'C9'))).toEqual([2500, 300, 2500, 850, false, true])
  })

  it('follows a member of a group inside a group', () => {
    // G13 doubles its child space inside G10, so S14 is 500x500 at (2000,1000) on the slide
    const inner =
      '<a:xfrm><a:off x="2000" y="0"/><a:ext cx="2000" cy="2000"/>' +
      '<a:chOff x="100" y="100"/><a:chExt cx="1000" cy="1000"/></a:xfrm>'
    const free = LINE(
      8,
      '<a:stCxn id="14" idx="2"/>',
      '<a:xfrm><a:off x="2250" y="1500"/><a:ext cx="750" cy="1500"/></a:xfrm>',
    )
    const body = GRP(10, HALF(), S11 + GRP(13, inner, BOX(14, [100, 100, 500, 500]))) + free
    const moved = edit(body, (s) => {
      named(s, 'S14').transform.offset = { x: 600, y: 100, cx: 500, cy: 500 }
    })
    expect(box(named(moved.slide, 'C8'))).toEqual([2750, 1500, 250, 1500, false, false])
    const turned = edit(body, (s) => {
      named(s, 'G13').transform.rot = 10800000
    })
    // bottom of S14 (2250,1500) half-turned about the centre of G13 on the slide (2500,1500)
    expect(box(named(turned.slide, 'C8'))).toEqual([2750, 1500, 250, 1500, false, false])
    const unglued = edit(body, (s) => {
      named(s, 'G10').transform.offset = { x: 0, y: 1000, cx: 2000, cy: 1000 }
    })
    expect(box(named(unglued.slide, 'C8'))).toEqual([1250, 1500, 1750, 1500, false, false])
  })

  it('a connector that is a member is written in its own group space', () => {
    const { slide, changed } = edit(GRP(10, HALF(), S11 + S12 + C15) + S2, (s) => {
      named(s, 'S2').transform.offset = { x: 5000, y: 1000, cx: 1000, cy: 600 }
    })
    expect(changed).toBe(1)
    // left of S2 is now (5000,1300) on the slide: (8000,600) in the child space of G10
    expect(box(named(slide, 'C15'))).toEqual([1000, 300, 7000, 300, false, false])
    const grp = named(slide, 'G10') as GroupElement
    expect(grp.anchor.originalXml).toContain(
      '<a:xfrm><a:off x="1000" y="300"/><a:ext cx="7000" cy="300"/></a:xfrm>',
    )
    expect(slide.structureDirty).toBe(true)
    // the frame is drawn around the members again and they stay where they were on the slide
    expect(grp.childOffset).toEqual({ x: 0, y: 0, cx: 8000, cy: 2000 })
    expect(grp.transform.offset).toEqual({ x: 1000, y: 1000, cx: 4000, cy: 1000 })
  })

  it('a group moved with its connector and both shapes in it changes nothing', () => {
    const both = LINE(
      16,
      '<a:stCxn id="11" idx="2"/><a:endCxn id="12" idx="0"/>',
      // not where this app would put it: an elbow as another app laid it out
      '<a:xfrm rot="5400000"><a:off x="900" y="700"/><a:ext cx="800" cy="3000"/></a:xfrm>',
    )
    const { slide, changed } = edit(GRP(10, HALF(), S11 + S12 + both) + S2, (s) => {
      const t = named(s, 'G10').transform
      t.offset = { x: 3000, y: 3000, cx: 1000, cy: 3000 }
      t.rot = 2700000
      t.flipV = true
    })
    expect(changed).toBe(0)
    expect(slide.structureDirty).toBeFalsy()
    expect((named(slide, 'G10') as GroupElement).anchor.originalXml).toContain(
      '<a:xfrm rot="5400000"><a:off x="900" y="700"/><a:ext cx="800" cy="3000"/></a:xfrm>',
    )
  })

  it('a connector moved with its group stays as it was while the shape it is glued to stays', () => {
    const { changed } = edit(GRP(10, HALF(), S12 + C15.replace('id="11"', 'id="12"')) + S2, (s) => {
      named(s, 'G10').transform.offset = { x: 0, y: 0, cx: 2000, cy: 1000 }
    })
    expect(changed).toBe(0)
  })

  it('keeps the rotation of a turned connector and still lands on the site', () => {
    const turned = LINE(
      9,
      '<a:stCxn id="2" idx="2"/>',
      // a quarter-turned box 400 wide, 1000 tall: runs from (5500,600) left to (4500,1000)
      '<a:xfrm rot="5400000"><a:off x="4800" y="300"/><a:ext cx="400" cy="1000"/></a:xfrm>',
    )
    const { slide } = edit(S2 + turned, (s) => {
      named(s, 'S2').transform.offset = { x: 5000, y: 200, cx: 1000, cy: 600 }
    })
    const t = named(slide, 'C9').transform
    expect(t.rot).toBe(5400000)
    // from (5500,800) to (4500,1000): 200 by 1000 before the turn, centred on (5000,900)
    expect(box(named(slide, 'C9'))).toEqual([4900, 400, 200, 1000, false, false])
  })

  it('an end whose shape is gone is unglued and stays, on the slide and in a group', () => {
    const { slide } = edit(GRP(10, HALF(), S11 + S12 + C15) + S2 + C9, (s) => {
      s.elements = s.elements.filter((e) => e.name !== 'S2')
    })
    const top = named(slide, 'C9')
    expect(top.connection).toEqual({ start: { id: 11, idx: 3 } })
    expect(top.anchor.originalXml).toContain(
      '<p:cNvCxnSpPr><a:stCxn id="11" idx="3"/></p:cNvCxnSpPr>',
    )
    expect(box(top)).toEqual([1500, 300, 3500, 850, false, true])
    const member = named(slide, 'C15')
    expect(member.connection).toEqual({ start: { id: 11, idx: 3 } })
    expect(box(member)).toEqual([1000, -1400, 7000, 1700, false, true])
    const xml = (named(slide, 'G10') as GroupElement).anchor.originalXml
    expect(xml).not.toContain('endCxn')
    expect(xml).toContain('<a:stCxn id="11" idx="3"/>')
  })

  it('leaves alone a connector another edit glued anew, one that is not glued, and a slide without any', () => {
    expect(connectorGlue(SLIDE(GRP(10, HALF(), S11 + S12) + S2))).toBeNull()
    const { slide, changed } = edit(TOP, (s) => {
      named(s, 'S2').transform.offset = { x: 6000, y: 2000, cx: 1000, cy: 600 }
      named(s, 'C9').connection = { start: { id: 11, idx: 3 }, end: { id: 2, idx: 0 } }
    })
    expect(changed).toBe(0)
    expect(box(named(slide, 'C9'))).toEqual([1500, 300, 3500, 850, false, true])
  })

  it('updateConnectorsForMoved takes a group for everything inside it', () => {
    const slide = SLIDE(TOP)
    const grp = named(slide, 'G10')
    grp.transform.offset = { x: 1000, y: 3000, cx: 2000, cy: 1000 }
    expect(updateConnectorsForMoved(slide, [grp.id])).toBe(1)
    expect(box(named(slide, 'C9'))).toEqual([1500, 300, 3500, 2850, false, true])
  })
})
