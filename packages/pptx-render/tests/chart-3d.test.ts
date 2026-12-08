/** The 3-D stage: columns, bars and line ribbons through a c:view3D, the bar shapes, the 3-D pie. */
import { describe, expect, it } from 'vitest'
import { buildChartSpaceXml, parseChartXml, type ChartModel } from '@genoffice/pptx-engine'
import { buildChartNode } from '../src/build-chart'
import {
  VIEW3D_DEFAULTS,
  ROUND_SHADING,
  fitStage,
  resolveView3D,
  roundShade,
  solidFaces,
  stageProjector,
  taperAt,
  type SolidSpec,
} from '../src/chart-3d'
import { makeViewport } from '../src/coords'
import { HeuristicMetrics } from '../src/metrics'
import type { ChartRenderNode } from '../src/render-tree'

const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280)
const metrics = new HeuristicMetrics()
const box = {
  x: 0,
  y: 0,
  w: 600,
  h: 400,
  centerX: 300,
  centerY: 200,
  rotationDeg: 0,
  flipH: false,
  flipV: false,
}
const data = {
  categories: ['C1', 'C2', 'C3', 'C4'],
  series: [
    { name: 'S1', values: [4.3, 2.5, 3.5, 4.5] },
    { name: 'S2', values: [2.4, 4.4, 1.8, 2.8] },
    { name: 'S3', values: [2, 2, 3, 5] },
  ],
  offset: { x: 0, y: 0, cx: 100, cy: 100 },
}
const node = (model: ChartModel): ChartRenderNode =>
  buildChartNode('r', 'e', model, box, vp, metrics)!
const written = (opts: Partial<Parameters<typeof buildChartSpaceXml>[0]>): ChartModel =>
  parseChartXml(buildChartSpaceXml({ kind: 'bar3D', gridlines: true, ...data, ...opts }))!
const coords = (d: string): Array<[number, number]> => {
  const n = d.match(/-?\d+(\.\d+)?/g)!.map(Number)
  return Array.from({ length: n.length / 2 }, (_, i) => [n[i * 2]!, n[i * 2 + 1]!])
}
const span = (paths: NonNullable<ChartRenderNode['paths']>) => {
  const pts = paths.flatMap((p) => coords(p.d))
  const xs = pts.map((p) => p[0])
  const ys = pts.map((p) => p[1])
  return { x0: Math.min(...xs), x1: Math.max(...xs), y0: Math.min(...ys), y1: Math.max(...ys) }
}
const inFrame = (n: ChartRenderNode) => {
  const s = span(n.paths!)
  expect(s.x0).toBeGreaterThanOrEqual(0)
  expect(s.y0).toBeGreaterThanOrEqual(0)
  expect(s.x1).toBeLessThanOrEqual(box.w)
  expect(s.y1).toBeLessThanOrEqual(box.h)
}

describe('c:view3D', () => {
  it('is read child by child, and a child left out takes the default of its kind', () => {
    const m = parseChartXml(`<c:chartSpace xmlns:c="c"><c:chart>
      <c:view3D><c:rotX val="40"/><c:hPercent val="60"/><c:depthPercent val="200"/><c:rAngAx/></c:view3D>
      <c:plotArea><c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>
      <c:ser><c:idx val="0"/><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
      <c:shape val="cylinder"/></c:bar3DChart></c:plotArea></c:chart></c:chartSpace>`)!
    expect(m.view3D).toEqual({ rotX: 40, hPct: 60, depthPct: 200, rAngAx: true })
    expect(m.barShape).toBe('cylinder')
    expect(resolveView3D('bar', m.view3D)).toEqual({
      rotX: 40,
      rotY: 20,
      rAngAx: true,
      perspective: 30,
      depthPct: 200,
      hPct: 60,
    })
    expect(resolveView3D('pie', undefined)).toEqual(VIEW3D_DEFAULTS.pie)
  })

  it('right-angle axes keep the front of the stage a rectangle; a turned view leans it', () => {
    const right = stageProjector(resolveView3D('bar', { rAngAx: true }), 100, 80, 40)
    expect(right.project([0, 0, 0])[1]).toBeCloseTo(right.project([100, 0, 0])[1], 6)
    expect(right.project([0, 0, 0])[0]).toBeCloseTo(right.project([0, 80, 0])[0], 6)
    // depth leans right and up
    expect(right.project([0, 0, 40])[0]).toBeGreaterThan(right.project([0, 0, 0])[0])
    expect(right.project([0, 0, 40])[1]).toBeLessThan(right.project([0, 0, 0])[1])
    const turned = stageProjector(
      resolveView3D('bar', { rAngAx: false, perspective: 0 }),
      100,
      80,
      40,
    )
    expect(turned.project([100, 0, 0])[1]).toBeGreaterThan(turned.project([0, 0, 0])[1])
  })

  it('perspective makes what is far smaller, more so the wider the field of view', () => {
    const width = (perspective: number, z: number) => {
      const cam = stageProjector(
        resolveView3D('bar', { rotX: 0, rotY: 0, perspective }),
        100,
        80,
        60,
      )
      return cam.project([100, 0, z])[0] - cam.project([0, 0, z])[0]
    }
    expect(width(0, 60)).toBeCloseTo(width(0, 0), 6)
    expect(width(30, 60)).toBeLessThan(width(30, 0))
    expect(width(120, 60) / width(120, 0)).toBeLessThan(width(30, 60) / width(30, 0))
  })

  it('hPercent fixes the height of the stage against its width', () => {
    const room = { x: 0, y: 0, w: 400, h: 300 }
    const fit = { wFill: 1, hFill: 1, xAlign: 0.5, yAlign: 0.5 }
    const flat = fitStage(resolveView3D('bar', { hPct: 50 }), 0.3, room, fit)
    expect(flat.h / flat.w).toBeCloseTo(0.5, 6)
    const free = fitStage(resolveView3D('bar', undefined), 0.3, room, fit)
    expect(free.h / free.w).toBeGreaterThan(0.5)
  })
})

describe('bar shapes', () => {
  const spec = (shape: SolidSpec['shape'], scaleTo: number): SolidSpec => ({
    shape,
    valueAxis: 1,
    across: 50,
    depth: 20,
    halfAcross: 10,
    halfDepth: 10,
    from: 0,
    to: 60,
    scaleFrom: 1,
    scaleTo,
  })
  const cam = stageProjector(resolveView3D('bar', { rAngAx: true }), 100, 80, 40)

  it('a box shows its top, right side and front, the front last and in full colour', () => {
    const faces = solidFaces(spec('box', 1), cam)
    expect(faces.map((f) => f.shade)).toEqual([0.76, 0.64, 1])
  })

  it('a cylinder has a round side and a cap; a cone and a pyramid come to a point', () => {
    const cylinder = solidFaces(spec('cylinder', 1), cam)
    expect(cylinder.filter((f) => f.round).length).toBeGreaterThan(8)
    expect(cylinder.filter((f) => !f.round)).toHaveLength(1)
    const cone = solidFaces(spec('cone', 0), cam)
    expect(cone.every((f) => f.round && f.pts.length === 3)).toBe(true)
    const pyramid = solidFaces(spec('pyramid', 0), cam)
    expect(pyramid.every((f) => f.pts.length === 3)).toBe(true)
    expect(pyramid.length).toBe(2)
  })

  it('a round side is shaded across its silhouette as PowerPoint shades it', () => {
    // dark at both edges, lighter than the fill a little right of the middle
    expect(roundShade(1, 0)).toBe(0.42)
    expect(roundShade(1, 1)).toBe(0.62)
    expect(roundShade(1, 13.5 / 24)).toBeCloseTo(1.07, 6)
    expect(Math.max(...ROUND_SHADING.column)).toBe(1.07)
    expect(roundShade(1, 0.25)).toBeCloseTo((0.9 + 0.93) / 2, 6)
    // a horizontal bar: lit from above, darkest underneath
    expect(roundShade(0, 0)).toBe(0.7)
    expect(roundShade(0, 1)).toBe(0.4)
    expect(roundShade(0, 10.5 / 24)).toBeCloseTo(1.16, 6)
    expect(ROUND_SHADING.column).toHaveLength(24)
    expect(ROUND_SHADING.bar).toHaveLength(24)
  })

  it('a cylinder: a smooth run of shades left to right under one flat cap', () => {
    const faces = solidFaces(spec('cylinder', 1), cam)
    const cap = faces.filter((f) => !f.round)
    expect(cap.map((f) => f.shade)).toEqual([0.76])
    const xOf = (f: (typeof faces)[number]) =>
      f.pts.reduce((a, p) => a + cam.project(p)[0], 0) / f.pts.length
    const side = faces.filter((f) => f.round).sort((a, b) => xOf(a) - xOf(b))
    expect(side.length).toBeGreaterThanOrEqual(28)
    const shades = side.map((f) => f.shade)
    expect(shades[0]).toBeLessThan(0.5)
    expect(shades[shades.length - 1]).toBeLessThan(0.7)
    const peak = shades.indexOf(Math.max(...shades))
    expect(shades[peak]).toBeGreaterThan(1.05)
    expect(shades[peak]).toBeLessThanOrEqual(1.07)
    const x0 = xOf(side[0]!)
    const where = (xOf(side[peak]!) - x0) / (xOf(side[side.length - 1]!) - x0)
    expect(where).toBeGreaterThan(0.48)
    expect(where).toBeLessThan(0.62)
    // one rise and one fall, and no step between neighbours that reads as a facet
    shades.forEach((s, i) => {
      if (!i) return
      const prev = shades[i - 1]!
      if (i <= peak) expect(s).toBeGreaterThanOrEqual(prev)
      else expect(s).toBeLessThanOrEqual(prev)
      expect(Math.abs(s - prev)).toBeLessThan(0.12)
    })
  })

  it('a cone is lit more on its left the more it leans back; a bar on its side is lit from above', () => {
    const left = (faces: ReturnType<typeof solidFaces>) =>
      faces
        .filter((f) => f.round)
        .map((f) => ({ x: f.pts.reduce((a, p) => a + cam.project(p)[0], 0), shade: f.shade }))
        .sort((a, b) => a.x - b.x)
    const cylinder = left(solidFaces(spec('cylinder', 1), cam))
    const cone = left(solidFaces(spec('cone', 0), cam))
    expect(cone[0]!.shade).toBeGreaterThan(cylinder[0]!.shade)
    expect(Math.max(...cone.map((f) => f.shade))).toBeGreaterThan(1.07)
    expect(cone[cone.length - 1]!.shade).toBeCloseTo(cylinder[cylinder.length - 1]!.shade, 1)
    // hanging from the axis its side faces down: no lift
    const hanging = left(solidFaces({ ...spec('cone', 0), to: -60 }, cam))
    expect(Math.max(...hanging.map((f) => f.shade))).toBeLessThanOrEqual(1.07)
    const lying = solidFaces({ ...spec('cylinder', 1), valueAxis: 0, across: 40 }, cam)
    const rows = lying
      .filter((f) => f.round)
      .map((f) => ({ y: f.pts.reduce((a, p) => a + cam.project(p)[1], 0), shade: f.shade }))
      .sort((a, b) => a.y - b.y)
    const brightest = rows.findIndex((r) => r.shade === Math.max(...rows.map((q) => q.shade)))
    expect(rows[brightest]!.shade).toBeGreaterThan(1.12)
    expect(brightest).toBeLessThan(rows.length / 2)
    expect(rows[rows.length - 1]!.shade).toBeLessThan(rows[0]!.shade)
    expect(lying.filter((f) => !f.round).map((f) => f.shade)).toEqual([0.64])
  })

  it('a cone tapers to its own tip, a coneToMax to the end of the axis', () => {
    expect(taperAt('cone', 3, 0, 3)).toBe(0)
    expect(taperAt('coneToMax', 3, 0, 6)).toBeCloseTo(0.5, 6)
    expect(taperAt('cylinder', 3, 0, 3)).toBe(1)
  })

  it('the chart shape and a series shape of its own are both drawn', () => {
    const base = written({})
    const boxes = node(base)
    const cones = node({ ...base, barShape: 'cone' })
    expect(cones.paths!.length).toBeGreaterThan(boxes.paths!.length)
    const mixed = node({
      ...base,
      series: base.series.map((s, i) => (i === 1 ? { ...s, shape: 'cylinder' as const } : s)),
    })
    expect(mixed.paths!.some((p) => p.stroke)).toBe(true)
    expect(boxes.paths!.every((p) => !p.stroke)).toBe(true)
    inFrame(cones)
  })
})

describe('3-D columns and bars on the stage', () => {
  it('clustered columns stand side by side in one row, three faces each', () => {
    const n = node(written({}))
    expect(n.bars).toHaveLength(0)
    expect(n.paths).toHaveLength(36)
    // the first three bars painted are the three series of the first category
    const fronts = n.paths!.filter((_, i) => i % 3 === 2).slice(0, 3)
    expect(fronts.map((p) => p.fill)).toEqual(['#4472C4', '#ED7D31', '#A5A5A5'])
    const x = fronts.map((p) => span([p]).x0)
    expect(x[0]).toBeLessThan(x[1]!)
    expect(x[1]).toBeLessThan(x[2]!)
    expect(n.picks).toHaveLength(12)
    inFrame(n)
  })

  it('stacked columns pile up to the sum; 100% stacked columns fill the axis', () => {
    const stacked = node(written({ kind: 'bar3DStacked' }))
    const ticks = stacked.labels.map((l) => Number(l.text)).filter((v) => Number.isFinite(v))
    // the tallest stack is 12.3
    expect(Math.max(...ticks)).toBeGreaterThanOrEqual(13)
    expect(Math.max(...ticks)).toBeLessThanOrEqual(14)
    const pct = node(written({ kind: 'bar3DPercentStacked' }))
    expect(pct.labels.map((l) => l.text)).toContain('100%')
    // every stack reaches the same height
    const tops = [0, 1, 2, 3].map((c) => span(pct.paths!.slice(c * 9, c * 9 + 9)).y0)
    for (const top of tops) expect(top).toBeCloseTo(tops[0]!, 1)
    inFrame(stacked)
  })

  it('values too small for the unit ladder still lay out', () => {
    const tiny = data.series.map((s) => ({ ...s, values: s.values.map((v) => v * 1e-12) }))
    expect(node(written({ series: tiny })).paths!.length).toBeGreaterThan(0)
  })

  it('"3-D Column" gives each series a row along the depth axis, with its name', () => {
    const model = written({ kind: 'bar3DStandard' })
    expect(model.view3D?.rAngAx).toBe(true)
    const n = node(model)
    // back row first
    expect(n.paths![2]!.fill).toBe('#A5A5A5')
    expect(n.labels.filter((l) => l.text === 'S2')).toHaveLength(2)
    inFrame(n)
  })

  it('horizontal bars run along the value axis, the first category at the bottom', () => {
    for (const kind of ['bar3D', 'bar3DStacked', 'bar3DPercentStacked'] as const) {
      const n = node(written({ kind, barDir: 'bar' }))
      expect(n.bars).toHaveLength(0)
      const c1 = n.labels.find((l) => l.text === 'C1')!
      const c4 = n.labels.find((l) => l.text === 'C4')!
      expect(c1.y).toBeGreaterThan(c4.y)
      expect(c1.x).toBeLessThan(span(n.paths!).x0)
      // value labels sit under the stage
      const zero = n.labels.find((l) => l.text === '0' || l.text === '0%')!
      expect(zero.y).toBeGreaterThan(span(n.paths!).y1 - 1)
      inFrame(n)
    }
    const wide = span(node(written({ barDir: 'bar' })).paths!)
    expect(wide.x1 - wide.x0).toBeGreaterThan(wide.y1 - wide.y0)
  })

  it('value gridlines run over the back wall and the wall the axis stands on, when the axis has them', () => {
    const withGrid = node(written({}))
    const without = node(written({ gridlines: false }))
    expect(withGrid.gridLines.length - without.gridLines.length).toBe(
      2 * withGrid.labels.filter((l) => /^\d+(\.\d+)?$/.test(l.text)).length,
    )
  })

  it('rotX and rotY turn the stage; depthPercent deepens it', () => {
    const base = written({ kind: 'bar3DStandard' })
    const turned = node({ ...base, view3D: { ...base.view3D, rotY: 60 } })
    const shallow = node(base)
    expect(span(turned.paths!)).not.toEqual(span(shallow.paths!))
    // the second line of each tick runs down the side wall, as long as the stage is deep
    const depthOf = (n: ChartRenderNode) => {
      const side = n.gridLines[1]!
      const back = n.gridLines[0]!
      return Math.hypot(side.x2 - side.x1, side.y2 - side.y1) / (back.x2 - back.x1)
    }
    const flat = written({})
    const deep = node({ ...flat, view3D: { ...flat.view3D, depthPct: 300 } })
    expect(depthOf(deep)).toBeGreaterThan(depthOf(node(flat)))
  })

  it('a tall stage takes a finer unit, as long as its labels keep their distance', () => {
    const tall = node(written({}))
    expect(tall.labels.map((l) => l.text)).toContain('4.5')
    const low = buildChartNode('r', 'e', written({}), { ...box, h: 170, centerY: 85 }, vp, metrics)!
    expect(low.labels.map((l) => l.text)).not.toContain('4.5')
    // a unit the file sets is kept
    const model = written({})
    const fixed = node({ ...model, valAxis: { ...model.valAxis, majorUnit: 1 } })
    expect(fixed.labels.map((l) => l.text)).not.toContain('4.5')
  })

  it('a stacked 3-D bar lists its series in order; side by side they are listed bottom to top', () => {
    const names = (n: ChartRenderNode) =>
      n.labels.filter((l) => /^S\d$/.test(l.text)).map((l) => l.text)
    expect(names(node(written({ kind: 'bar3DStacked', barDir: 'bar' })))).toEqual([
      'S1',
      'S2',
      'S3',
    ])
    expect(names(node(written({ barDir: 'bar' })))).toEqual(['S3', 'S2', 'S1'])
  })

  it('data labels follow the bars', () => {
    const n = node(written({ dataLabels: true }))
    expect(n.labels.filter((l) => l.text === '4.3')).toHaveLength(1)
  })
})

describe('3-D line', () => {
  const model = written({ kind: 'line3D' })

  it('is written as c:line3DChart with a series axis and read back as a line on the stage', () => {
    expect(model.kind).toBe('line')
    expect(model.line3D).toEqual({ gapDepthPct: 150, serAxLabels: true })
    expect(model.view3D).toEqual({ rotX: 15, rotY: 20, rAngAx: false })
  })

  it('draws a ribbon per series, the last series at the back', () => {
    const n = node(model)
    expect(n.polylines).toHaveLength(0)
    // three segments between four points, per series
    expect(n.paths).toHaveLength(9)
    const tone = (fill: string) => parseInt(fill.slice(1, 3), 16) - parseInt(fill.slice(5, 7), 16)
    // grey has no hue; the blue series is painted last
    expect(Math.abs(tone(n.paths![0]!.fill))).toBeLessThan(10)
    expect(tone(n.paths![8]!.fill)).toBeLessThan(-40)
    expect(n.labels.filter((l) => l.text === 'S3')).toHaveLength(2)
    expect(n.picks!.some((p) => p.row === 2)).toBe(true)
    inFrame(n)
  })

  it('a gap in a series breaks its ribbon', () => {
    const gap = node({
      ...model,
      series: model.series.map((s, i) => (i === 0 ? { ...s, values: [1, null, 3, 4] } : s)),
    })
    expect(gap.paths).toHaveLength(7)
  })

  it('a line chart that is not 3-D is drawn as before, with polylines', () => {
    const flat = parseChartXml(buildChartSpaceXml({ kind: 'lineNoMarkers', ...data }))!
    expect(flat.line3D).toBeUndefined()
    expect(node(flat).polylines.length).toBeGreaterThan(0)
    expect(node(flat).paths ?? []).toHaveLength(0)
  })
})

describe('3-D pie', () => {
  const pie: ChartModel = {
    kind: 'pie',
    pseudo3D: true,
    categories: ['a', 'b', 'c', 'd'],
    series: [{ name: 'Sales', values: [8.2, 3.2, 1.4, 1.2] }],
  }
  const tops = (n: ChartRenderNode) => n.paths!.filter((p) => p.stroke === '#ffffff')

  it('has a rim under the front and one top per slice, each a pick', () => {
    const n = node(pie)
    expect(tops(n)).toHaveLength(4)
    expect(n.paths!.length).toBeGreaterThan(4)
    expect(n.picks!.map((p) => p.pt)).toEqual([0, 1, 2, 3])
    inFrame(n)
  })

  it('perspective makes the near half of the disc larger than the far half', () => {
    const halves = (perspective: number) => {
      const s = span(tops(node({ ...pie, view3D: { perspective } })))
      const mid = coords(tops(node({ ...pie, view3D: { perspective } }))[0]!.d)[0]!
      return (s.y1 - mid[1]) / (mid[1] - s.y0)
    }
    expect(halves(0)).toBeCloseTo(1, 1)
    expect(halves(120)).toBeGreaterThan(halves(30))
    expect(halves(30)).toBeGreaterThan(1)
  })

  it('hPercent sets the thickness, rotY turns the first slice, explosion opens cut faces', () => {
    const height = (n: ChartRenderNode) => span(n.paths!).y1 - span(tops(n)).y1
    expect(height(node({ ...pie, view3D: { hPct: 200 } }))).toBeGreaterThan(height(node(pie)) * 1.5)
    const first = (n: ChartRenderNode) => coords(tops(n)[0]!.d)[1]!
    expect(first(node({ ...pie, view3D: { rotY: 90 } }))[0]).toBeGreaterThan(
      first(node(pie))[0] + 20,
    )
    const exploded = node({ ...pie, series: [{ ...pie.series[0]!, explosionPct: 20 }] })
    expect(exploded.paths!.length).toBeGreaterThan(node(pie).paths!.length)
    inFrame(exploded)
  })
})

describe('3-D surface', () => {
  const surface = (view3D: ChartModel['view3D']): ChartModel => ({
    kind: 'surface',
    categories: data.categories,
    series: data.series,
    surface: { threeD: true, wireframe: false, rotX: 15, rotY: 20 },
    view3D,
  })

  it('is seen in perspective unless the file sets it to 0; the contour stays the flat view', () => {
    const parallel = node(surface({ perspective: 0 }))
    const near = node(surface({ perspective: 120 }))
    expect(span(near.paths!)).not.toEqual(span(parallel.paths!))
    // no c:perspective: PowerPoint's default
    expect(span(node(surface({})).paths!)).toEqual(span(node(surface({ perspective: 30 })).paths!))
    const contour = (view3D: ChartModel['view3D']) =>
      node({ ...surface(view3D), surface: { threeD: false, wireframe: false, rotX: 90, rotY: 0 } })
    expect(contour({ perspective: 120 }).paths).toEqual(contour({ perspective: 0 }).paths)
  })
})

describe('3-D bubble', () => {
  it('a c:bubble3D series is drawn as shaded spheres, a flat one as discs', () => {
    const bubbles = (kind: 'bubble' | 'bubble3D') =>
      node(
        parseChartXml(
          buildChartSpaceXml({
            kind,
            categories: ['0.7', '1.8', '2.6'],
            series: [
              { name: 'Y', values: [2.7, 3.2, 0.8] },
              { name: 'Size', values: [10, 4, 8] },
            ],
            offset: data.offset,
          }),
        )!,
      )
    const flat = bubbles('bubble')
    const round = bubbles('bubble3D')
    expect(flat.markers).toHaveLength(3)
    expect(round.markers.length).toBeGreaterThan(3 * 8)
    // the outermost disc of a sphere is the bubble itself
    expect(round.markers[0]).toMatchObject({ x: flat.markers[0]!.x, r: flat.markers[0]!.r })
    expect(round.picks).toHaveLength(flat.picks!.length)
  })
})

describe('3-D area on the stage', () => {
  const dates = ['1/5/2002', '1/6/2002', '1/7/2002', '1/8/2002', '1/9/2002']
  const rowsOf = [
    { name: 'S1', values: [32, 32, 28, 12, 15] },
    { name: 'S2', values: [12, 12, 12, 21, 28] },
  ]
  const area = (kind: 'area3D' | 'area3DStacked' | 'area3DPercentStacked') =>
    parseChartXml(
      buildChartSpaceXml({
        kind,
        categories: dates,
        series: rowsOf,
        offset: data.offset,
        gridlines: true,
      }),
    )!
  const depthOf = (n: ChartRenderNode) => {
    const side = n.gridLines[1]!
    const back = n.gridLines[0]!
    return (
      Math.hypot(side.x2 - side.x1, side.y2 - side.y1) /
      Math.hypot(back.x2 - back.x1, back.y2 - back.y1)
    )
  }

  it('a slab per series, the last at the back, its points on the category ticks', () => {
    const n = node(area('area3D'))
    // back row first: its front face is the last of its six faces
    expect(n.paths).toHaveLength(12)
    expect(n.paths![5]!.fill).toBe('#ED7D31')
    expect(n.paths![11]!.fill).toBe('#4472C4')
    // the front face reaches both ends of the category axis
    const front = span([n.paths![11]!])
    const first = n.labels.find((l) => l.text === '1/5/2002')!
    const last = n.labels.find((l) => l.text === '1/9/2002')!
    expect(first.x).toBeLessThan(front.x0 + 2)
    expect(last.x + 80).toBeGreaterThan(front.x1)
    expect(n.labels.filter((l) => l.text === 'S2')).toHaveLength(2)
    expect(n.picks!.some((p) => p.row === 1)).toBe(true)
    inFrame(n)
  })

  it('stacked slabs share one row; 100% stacked fills the axis', () => {
    const stacked = node(area('area3DStacked'))
    // two fronts, two end caps, the roof of the upper band only
    expect(stacked.paths).toHaveLength(8)
    expect(stacked.labels.map((l) => l.text)).toContain('45')
    expect(node(area('area3DPercentStacked')).labels.map((l) => l.text)).toContain('100%')
    expect(depthOf(stacked)).toBeLessThan(depthOf(node(area('area3D'))))
  })

  it('honours its c:view3D: right-angle axes, rotation, perspective, depth and height', () => {
    const base = area('area3D')
    const view = (v: ChartModel['view3D']) => node({ ...base, view3D: { ...base.view3D, ...v } })
    const turned = view({})
    const front = (n: ChartRenderNode) => coords(n.paths![11]!.d)
    // seen turned, the floor edge of the front face leans; with right-angle axes it is level
    const lean = (n: ChartRenderNode) => {
      const p = front(n)
      return Math.abs(p[p.length - 1]![1] - p[p.length - 5]![1])
    }
    expect(lean(turned)).toBeGreaterThan(5)
    expect(lean(view({ rAngAx: true }))).toBeLessThan(0.01)
    expect(span(view({ rotY: 50 }).paths!)).not.toEqual(span(turned.paths!))
    expect(span(view({ perspective: 120 }).paths!)).not.toEqual(span(turned.paths!))
    expect(depthOf(view({ depthPct: 300 }))).toBeGreaterThan(depthOf(turned) * 1.5)
    const flat = span(view({ hPct: 20, rAngAx: true }).paths!)
    const tall = span(view({ hPct: 80, rAngAx: true }).paths!)
    expect((flat.y1 - flat.y0) / (flat.x1 - flat.x0)).toBeLessThan(
      (tall.y1 - tall.y0) / (tall.x1 - tall.x0),
    )
  })
})

describe('axes, labels and walls on the stage', () => {
  it('axis titles lie under the stage and read upwards beside it, and take room from it', () => {
    const plain = node(written({}))
    const titled = node(written({ catAxisTitle: 'Regions', valAxisTitle: 'Sales' }))
    const under = titled.labels.find((l) => l.text === 'Regions')!
    const beside = titled.labels.find((l) => l.text === 'Sales')!
    expect(under.rotationDeg).toBeUndefined()
    expect(beside.rotationDeg).toBe(-90)
    const stage = span(titled.paths!)
    expect(under.y).toBeGreaterThan(stage.y1)
    expect(beside.x).toBeLessThan(stage.x0)
    expect(stage.x0).toBeGreaterThan(span(plain.paths!).x0)
    expect(stage.y1).toBeLessThan(span(plain.paths!).y1)
    // a horizontal bar swaps them
    const bar = node(written({ barDir: 'bar', catAxisTitle: 'Regions', valAxisTitle: 'Sales' }))
    expect(bar.labels.find((l) => l.text === 'Regions')!.rotationDeg).toBe(-90)
    expect(bar.labels.find((l) => l.text === 'Sales')!.rotationDeg).toBeUndefined()
  })

  it('tick marks stand out from an axis that has them', () => {
    const plain = node(written({}))
    const ticked = node(written({ catAxisTickOut: true, valAxisTickOut: true }))
    const tickLabels = ticked.labels.filter((l) => /^\d+(\.\d+)?$/.test(l.text)).length
    // one per slot boundary and one per value tick
    expect(ticked.axisLines.length - plain.axisLines.length).toBe(5 + tickLabels)
  })

  it('category labels too wide for their slot wrap, then turn 45°; c:tickLblSkip thins them', () => {
    const long = [
      'North America and Canada',
      'Europe, Middle East and Africa',
      'Asia',
      'Latin America',
    ]
    const wrapped = node(written({ categories: long }))
    expect(wrapped.labels.map((l) => l.text)).toContain('North America and')
    expect(wrapped.labels.every((l) => !l.rotationDeg)).toBe(true)
    const many = Array.from({ length: 14 }, (_, i) => `Category number ${i + 1}`)
    const values = many.map((_, i) => (i % 5) + 1)
    const crowded = written({ categories: many, series: [{ name: 'S', values }] })
    const turned = node(crowded).labels.filter((l) => l.text.startsWith('Category number'))
    expect(turned).toHaveLength(14)
    expect(turned.every((l) => l.rotationDeg === -45)).toBe(true)
    // the turned labels take their band from the stage
    expect(span(node(crowded).paths!).y1).toBeLessThan(span(node(written({})).paths!).y1)
    const skipped = node({ ...crowded, catAxis: { ...crowded.catAxis, tickLblSkip: 3 } })
    expect(skipped.labels.filter((l) => l.text.startsWith('Category number'))).toHaveLength(5)
    const upright = node({ ...crowded, catAxis: { ...crowded.catAxis, labelRotDeg: -90 } })
    expect(upright.labels.some((l) => l.rotationDeg === -90)).toBe(true)
  })

  it('data labels sit where c:dLblPos says', () => {
    const base = written({ dataLabels: true })
    const at = (m: ChartModel) => node(m).labels.find((l) => l.text === '4.3')!
    const outside = at(base)
    const inside = at({ ...base, dataLabelPos: 'inEnd' })
    const middle = at({ ...base, dataLabelPos: 'ctr' })
    expect(outside.y).toBeLessThan(inside.y)
    expect(inside.y).toBeLessThan(middle.y)
    // a line's point: above it, or to its right
    const line = written({ kind: 'line3D', dataLabels: true })
    const above = at(line)
    const right = at({ ...line, dataLabelPos: 'r' })
    expect(right.x).toBeGreaterThan(above.x)
    expect(right.y).toBeGreaterThan(above.y)
  })

  it('crowding is judged against the stage, not the frame: a narrow plot area wraps sooner', () => {
    const cats = ['North America', 'Western Europe', 'Asia Pacific', 'Latin America']
    const wide = written({ categories: cats })
    const lines = (m: ChartModel) =>
      node(m).labels.filter((l) => /America|Europe|Pacific|North|Western|Asia|Latin/.test(l.text))
    expect(lines(wide)).toHaveLength(4)
    const narrow = lines({ ...wide, plotLayout: { x: 0.3, y: 0.1, w: 0.4, h: 0.6 } })
    expect(narrow.length).toBeGreaterThan(4)
  })

  it('a plot area laid out by hand is where the stage stands', () => {
    const base = written({})
    const s = span(node({ ...base, plotLayout: { x: 0.3, y: 0.2, w: 0.5, h: 0.5 } }).paths!)
    expect(s.x0).toBeGreaterThanOrEqual(0.3 * box.w - 1)
    expect(s.x1).toBeLessThanOrEqual(0.8 * box.w + 1)
    expect(s.y0).toBeGreaterThanOrEqual(0.2 * box.h - 1)
    expect(s.y1).toBeLessThanOrEqual(0.7 * box.h + 1)
  })

  it('walls with a fill are painted under the gridlines and the bars; a thick floor is a slab', () => {
    const base = written({})
    const plain = node(base)
    const walls = { back: { fill: '#F2F2F2', line: '#BFBFBF' }, side: { fill: '#E4E4E4' } }
    const painted = node({ ...base, walls })
    expect(painted.paths!.slice(0, 2).map((p) => p.fill)).toEqual(['#F2F2F2', '#E4E4E4'])
    expect(painted.paths![0]!.stroke).toBe('#BFBFBF')
    // the gridlines move into the painted order, over the walls
    expect(painted.gridLines).toHaveLength(0)
    expect(painted.paths!.length).toBe(plain.paths!.length + 2 + plain.gridLines.length)
    expect(painted.paths![2]).toMatchObject({ fill: 'transparent' })
    const slab = node({ ...base, walls: { floor: { fill: '#C9C9C9', thicknessPct: 12 } } })
    // the floor, its front edge and its far edge
    expect(slab.paths!.length).toBe(plain.paths!.length + 3 + plain.gridLines.length)
    // the category labels hang under the slab's front edge
    const label = slab.labels.find((l) => l.text === 'C1')!
    expect(label.y).toBeGreaterThan(span([slab.paths![1]!]).y1)
    // and the stage gives up that much room, so they stay inside the frame
    const thick = node({ ...base, walls: { floor: { fill: '#C9C9C9', thicknessPct: 40 } } })
    const low = thick.labels.find((l) => l.text === 'C1')!
    expect(low.y + low.fontSizePx).toBeLessThan(box.h)
    expect(low.y).toBeGreaterThan(span([thick.paths![1]!]).y1)
    // a horizontal bar stands on the upright wall: its floor is that one
    const bar = node({ ...written({ barDir: 'bar' }), walls: { floor: { fill: '#C9C9C9' } } })
    const quad = coords(bar.paths![0]!.d)
    expect(Math.max(...quad.map((p) => p[0])) - Math.min(...quad.map((p) => p[0]))).toBeLessThan(
      Math.max(...quad.map((p) => p[1])) - Math.min(...quad.map((p) => p[1])),
    )
  })

  it('ribbons that cross are painted row by row, the front row last', () => {
    const cross = written({
      kind: 'line3D',
      series: [
        { name: 'Up', values: [1, 2, 4, 5] },
        { name: 'Down', values: [5, 4, 2, 1] },
      ],
      colorScheme: ['#0000FF', '#FF0000'],
    })
    for (const view3D of [{}, { rAngAx: true }, { rotY: 70, perspective: 120 }, { rotX: 60 }]) {
      const n = node({ ...cross, view3D: { ...cross.view3D, ...view3D } })
      const red = (fill: string) => parseInt(fill.slice(1, 3), 16) > parseInt(fill.slice(5, 7), 16)
      // every face of the back ribbon comes before every face of the front one
      expect(n.paths!.map((p) => red(p.fill))).toEqual([true, true, true, false, false, false])
    }
  })
})
