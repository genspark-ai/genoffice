import { describe, it, expect } from 'vitest'
import {
  connectionSiteForSide,
  connectionSitePoints,
  connectionSites,
  type GroupElement,
  type SlideElement,
  type TextElement,
} from '../src/index'
import { PRESET_CONNECTION_SITES } from '../src/preset-connection-sites'

const M = 1_000_000

function shape(prst: string | undefined, extra: Partial<TextElement> = {}): TextElement {
  return {
    id: `el_${prst}`,
    type: 'shape',
    anchor: { spIndex: 0, originalXml: '', range: [0, 0] },
    transform: { offset: { x: 0, y: 0, cx: 2 * M, cy: M }, rot: 0, flipH: false, flipV: false },
    ...(prst ? { presetGeometry: prst } : {}),
    ...extra,
  }
}

const rounded = (el: SlideElement) =>
  connectionSites(el).map((s) => [Math.round(s.u * 1000) / 1000, Math.round(s.v * 1000) / 1000])

describe('connection sites', () => {
  it('a rectangle has its four edge midpoints: top, left, bottom, right', () => {
    const sites = [
      [0.5, 0],
      [0, 0.5],
      [0.5, 1],
      [1, 0.5],
    ]
    expect(rounded(shape('rect'))).toEqual(sites)
    expect(rounded(shape(undefined))).toEqual(sites)
    expect(rounded(shape('roundRect'))).toEqual(sites)
  })

  it('an ellipse has eight, the diagonal ones between the edge midpoints', () => {
    const sites = rounded(shape('ellipse'))
    expect(sites).toHaveLength(8)
    expect(sites[1]).toEqual([0.146, 0.146])
    expect(sites[6]).toEqual([1, 0.5])
    expect(connectionSiteForSide(shape('ellipse'), 'right')).toBe(6)
  })

  it('a triangle follows its apex', () => {
    expect(rounded(shape('triangle'))).toEqual([
      [0.5, 0],
      [0.25, 0.5],
      [0, 1],
      [0.5, 1],
      [1, 1],
      [0.75, 0.5],
    ])
    const leaning = rounded(shape('triangle', { adjust: { adj: 100000 } }))
    expect(leaning[0]).toEqual([1, 0])
    expect(leaning[1]).toEqual([0.5, 0.5])
  })

  it('the side of a preset that starts elsewhere is the site at that edge', () => {
    const callout = shape('wedgeRectCallout')
    const sites = rounded(callout)
    expect(sites[connectionSiteForSide(callout, 'top')]).toEqual([0.5, 0])
    expect(sites[connectionSiteForSide(callout, 'left')]).toEqual([0, 0.5])
  })

  it('a custom geometry gives the sites it declares, the edge midpoints when it declares none', () => {
    const geom = (cxn: string) =>
      `<p:sp><p:spPr><a:custGeom><a:avLst/><a:gdLst><a:gd name="x1" fmla="*/ w 1 4"/></a:gdLst>` +
      `<a:ahLst/>${cxn}<a:rect l="0" t="0" r="r" b="b"/><a:pathLst/></a:custGeom></p:spPr></p:sp>`
    const custom = (cxn: string) =>
      shape(undefined, {
        customGeometry: { path: 'M0 0Z' },
        anchor: { spIndex: 0, originalXml: geom(cxn), range: [0, 0] },
      })
    const declared = custom(
      '<a:cxnLst><a:cxn ang="0"><a:pos x="x1" y="b"/></a:cxn><a:cxn ang="0"><a:pos x="r" y="0"/></a:cxn></a:cxnLst>',
    )
    expect(rounded(declared)).toEqual([
      [0.25, 1],
      [1, 0],
    ])
    expect(rounded(custom('<a:cxnLst/>'))).toHaveLength(4)
  })

  it('every listed preset has sites inside or near its box', () => {
    for (const [names] of PRESET_CONNECTION_SITES) {
      for (const prst of names.split(' ')) {
        const sites = connectionSites(shape(prst))
        expect(sites.length, prst).toBeGreaterThan(0)
        for (const s of sites) {
          expect(Number.isFinite(s.u) && Number.isFinite(s.v), prst).toBe(true)
          expect(Math.abs(s.u - 0.5), prst).toBeLessThan(2)
          expect(Math.abs(s.v - 0.5), prst).toBeLessThan(2)
        }
      }
    }
  })

  it('a member of a turned, scaled group has its sites where the slide shows them', () => {
    const member = shape('rect', {
      transform: {
        offset: { x: M, y: 0, cx: M, cy: M },
        rot: 0,
        flipH: false,
        flipV: false,
      },
    })
    const group = {
      id: 'grp',
      type: 'group',
      anchor: { spIndex: 0, originalXml: '', range: [0, 0] },
      // a 2M x 1M child space shown twice as large and turned half a turn
      transform: {
        offset: { x: 0, y: 0, cx: 4 * M, cy: 2 * M },
        rot: 180 * 60000,
        flipH: false,
        flipV: false,
      },
      childOffset: { x: 0, y: 0, cx: 2 * M, cy: M },
      children: [member],
    } as GroupElement
    const points = connectionSitePoints({ el: member, groups: [group] }).map((p) => [
      Math.round(p.x),
      Math.round(p.y),
    ])
    // unturned the member covers x 2M..4M; half a turn puts it at x 0..2M with top and bottom swapped
    expect(points).toEqual([
      [M, 2 * M],
      [2 * M, M],
      [M, 0],
      [0, M],
    ])
  })
})
