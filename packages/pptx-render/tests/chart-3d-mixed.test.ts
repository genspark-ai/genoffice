/** The 3-D stage with more than one chart type, gradient series, crowded labels and a data table. */
import { describe, expect, it } from 'vitest'
import { buildChartSpaceXml, parseChartXml, type ChartModel } from '@genoffice/pptx-engine'
import { buildChartNode } from '../src/build-chart'
import {
  gradientBandCount,
  gradientBands,
  gradientColorAt,
  stageProjector,
  resolveView3D,
  type Vec3,
} from '../src/chart-3d'
import { makeViewport } from '../src/coords'
import { HeuristicMetrics } from '../src/metrics'
import type { ChartRenderNode } from '../src/render-tree'

const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280)
const metrics = new HeuristicMetrics()
const boxOf = (w: number, h: number) => ({
  x: 0,
  y: 0,
  w,
  h,
  centerX: w / 2,
  centerY: h / 2,
  rotationDeg: 0,
  flipH: false,
  flipV: false,
})
const box = boxOf(600, 400)
const data = {
  categories: ['C1', 'C2', 'C3', 'C4'],
  series: [
    { name: 'S1', values: [4.3, 2.5, 3.5, 4.5] },
    { name: 'S2', values: [2.4, 4.4, 1.8, 2.8] },
    { name: 'S3', values: [2, 2, 3, 5] },
  ],
  offset: { x: 0, y: 0, cx: 100, cy: 100 },
}
type Opts = Partial<Parameters<typeof buildChartSpaceXml>[0]>
const written = (opts: Opts): ChartModel =>
  parseChartXml(buildChartSpaceXml({ kind: 'bar3D', gridlines: true, ...data, ...opts }))!
const node = (model: ChartModel, b = box): ChartRenderNode =>
  buildChartNode('r', 'e', model, b, vp, metrics)!
const coords = (d: string): Array<[number, number]> => {
  const n = d.match(/-?\d+(\.\d+)?/g)!.map(Number)
  return Array.from({ length: n.length / 2 }, (_, i) => [n[i * 2]!, n[i * 2 + 1]!])
}
const bottomOf = (n: ChartRenderNode) =>
  Math.max(...n.paths!.flatMap((p) => coords(p.d).map((c) => c[1])))
const rowsPicked = (n: ChartRenderNode) => [...new Set(n.picks!.map((p) => p.row))].sort()
const area = (pts: Vec3[]) => {
  // every test face lies in a plane of constant z
  let a = 0
  pts.forEach((p, i) => {
    const q = pts[(i + 1) % pts.length]!
    a += p[0] * q[1] - q[0] * p[1]
  })
  return Math.abs(a) / 2
}

describe('two chart types on one 3-D stage', () => {
  const mixed = (second: 'line' | 'area', first: 'bar' | 'area' = 'bar') =>
    written({
      kind: first === 'bar' ? 'bar3D' : 'area3D',
      plots: [
        {
          kind: first,
          grouping: first === 'bar' ? 'clustered' : 'standard',
          count: 2,
          threeD: true,
        },
        { kind: second, grouping: 'standard', count: 1, threeD: true },
      ],
    })

  it.each([
    ['bar', 'line'],
    ['bar', 'area'],
    ['area', 'line'],
  ] as const)('%s and %s stand on the stage together', (first, second) => {
    const model = mixed(second, first)
    expect(model.series.map((s) => s.plotKind)).toEqual([first, first, second])
    const n = node(model)
    // nothing of the flat pipeline: no flat bars, lines or markers
    expect(n.bars).toHaveLength(0)
    expect(n.polylines).toHaveLength(0)
    expect(n.paths!.length).toBeGreaterThan(8)
    expect(rowsPicked(n)).toEqual([0, 1, 2])
    for (const p of n.paths!)
      for (const [x, y] of coords(p.d)) {
        expect(x).toBeGreaterThanOrEqual(0)
        expect(x).toBeLessThanOrEqual(box.w)
        expect(y).toBeGreaterThanOrEqual(0)
        expect(y).toBeLessThanOrEqual(box.h)
      }
  })

  // what PowerPoint draws for the same parts, measured from its PDF export
  const rowOrder = (n: ChartRenderNode) => {
    const rows: number[] = []
    for (const p of n.picks!) if (rows[rows.length - 1] !== p.row) rows.push(p.row)
    return rows
  }
  const serAxisNames = (n: ChartRenderNode) =>
    ['S1', 'S2', 'S3']
      .map((name) => n.labels.filter((l) => l.text === name).sort((a, b) => b.x - a.x)[0]!)
      .sort((a, b) => b.y - a.y)
      .map((l) => l.text)

  it('columns side by side beside a line stand a row per series, the line across the whole depth', () => {
    const model = mixed('line')
    expect(model.plots3D).toEqual([
      { kind: 'bar', grouping: 'clustered', count: 2, onSerAx: false },
      { kind: 'line', grouping: 'standard', count: 1, onSerAx: true },
    ])
    const n = node(model)
    const bottomOfPick = (m: ChartRenderNode, row: number) => {
      const poly = (m.picks!.find((p) => p.row === row && p.pt === 0) as { poly: number[] }).poly
      return Math.max(...poly.filter((_, i) => i % 2 === 1))
    }
    // the second series stands behind the first, not beside it
    expect(bottomOfPick(n, 1)).toBeLessThan(bottomOfPick(n, 0) - 5)
    const alone = node(written({ kind: 'bar3D', series: data.series.slice(0, 2) }))
    expect(bottomOfPick(alone, 1)).toBeCloseTo(bottomOfPick(alone, 0), 3)
    // far row, the ribbon through the middle, near row: each covers what is behind it
    expect(rowOrder(n)).toEqual([1, 2, 0])
    expect(rowOrder(node(mixed('area')))).toEqual([1, 2, 0])
  })

  it('types on one series axis share its rows: lines in front, then columns, then areas', () => {
    const plots = (second: 'line' | 'area', first: 'bar' | 'area' = 'bar') =>
      written({
        kind: first === 'bar' ? 'bar3D' : 'area3D',
        plots: [
          { kind: first, grouping: 'standard', count: 2, threeD: true },
          { kind: second, grouping: 'standard', count: 1, threeD: true },
        ],
      })
    // front to back, as the names along the series axis read from the bottom up
    expect(serAxisNames(node(plots('line')))).toEqual(['S3', 'S1', 'S2'])
    expect(serAxisNames(node(plots('area')))).toEqual(['S1', 'S2', 'S3'])
    expect(serAxisNames(node(plots('line', 'area')))).toEqual(['S3', 'S1', 'S2'])
    expect(rowOrder(node(plots('line')))).toEqual([1, 0, 2])
  })

  it('stacked columns and columns side by side stand in the same place, each from the floor', () => {
    const model = written({
      kind: 'bar3DStacked',
      plots: [
        { kind: 'bar', grouping: 'stacked', count: 2, threeD: true },
        { kind: 'bar', grouping: 'clustered', count: 1, threeD: true },
      ],
    })
    const n = node(model)
    const ticks = n.labels.map((l) => Number(l.text)).filter((v) => Number.isFinite(v))
    // the stack of the first two reaches 7.3; the third is not added to it
    expect(Math.max(...ticks)).toBe(8)
    const span = (row: number) => {
      const poly = (n.picks!.find((p) => p.row === row && p.pt === 0) as { poly: number[] }).poly
      return {
        x0: Math.min(...poly.filter((_, i) => i % 2 === 0)),
        bottom: Math.max(...poly.filter((_, i) => i % 2 === 1)),
      }
    }
    expect(span(2).x0).toBeCloseTo(span(0).x0, 3)
    expect(span(2).bottom).toBeCloseTo(span(0).bottom, 3)
    expect(span(1).bottom).toBeLessThan(span(0).bottom - 20)
    // in one place: the stack's foot, the other type's column over it, the stack's top last
    expect(n.picks!.filter((p) => p.pt === 0).map((p) => p.row)).toEqual([0, 2, 1])
    // the third series' end lies inside the stack: no cap, so a face less than a free column
    const alone = node(written({ kind: 'bar3D', series: data.series.slice(2) }))
    expect(n.paths!.length).toBeLessThan(alone.paths!.length * 3)
  })

  it('each type scales and stacks by its own series', () => {
    const model = written({
      kind: 'bar3DStacked',
      plots: [
        { kind: 'bar', grouping: 'stacked', count: 2, threeD: true },
        { kind: 'line', grouping: 'standard', count: 1, threeD: true },
      ],
    })
    const ticks = node(model)
      .labels.map((l) => Number(l.text))
      .filter((v) => Number.isFinite(v))
    // the stack of the two column series reaches 7.3; the line's 5 does not add to it
    expect(Math.max(...ticks)).toBe(8)
  })

  it('a flat type beside a 3-D one, and horizontal bars with another type, stay off the stage', () => {
    const flatLine = written({
      kind: 'bar3D',
      plots: [
        { kind: 'bar', grouping: 'clustered', count: 2, threeD: true },
        { kind: 'line', grouping: 'standard', count: 1 },
      ],
    })
    expect(flatLine.bar3D).toBeDefined()
    expect(flatLine.line3D).toBeUndefined()
    expect(node(flatLine).bars.length).toBeGreaterThan(0)
    const sideways = written({
      kind: 'bar3D',
      barDir: 'bar',
      plots: [
        { kind: 'bar', grouping: 'clustered', count: 2, threeD: true },
        { kind: 'line', grouping: 'standard', count: 1, threeD: true },
      ],
    })
    expect(node(sideways).bars.length).toBeGreaterThan(0)
  })
})

describe('a gradient on a series of the stage', () => {
  const grad = (angle: number) => ({
    type: 'gradient' as const,
    stops: [
      { pos: 0, color: '#FF0000' },
      { pos: 1, color: '#0000FF' },
    ],
    angle: angle * 60000,
  })
  const fills = (n: ChartRenderNode, row: number) => {
    // the faces of the first column of the series: paths inside its picked outline
    const pick = n.picks!.find((p) => p.row === row && p.pt === 0)! as { poly: number[] }
    const xs = pick.poly.filter((_, i) => i % 2 === 0)
    const ys = pick.poly.filter((_, i) => i % 2 === 1)
    const inside = (d: string) =>
      coords(d).every(
        ([x, y]) =>
          x >= Math.min(...xs) - 0.5 &&
          x <= Math.max(...xs) + 0.5 &&
          y >= Math.min(...ys) - 0.5 &&
          y <= Math.max(...ys) + 0.5,
      )
    return n.paths!.filter((p) => inside(p.d))
  }

  it('paints each face in bands from the first stop to the last', () => {
    const model = written({ kind: 'bar3D', series: data.series.slice(0, 1) })
    const plain = node(model)
    model.series[0]!.gradFill = grad(90)
    const n = node(model)
    expect(n.paths!.length).toBeGreaterThan(plain.paths!.length * 4)
    const front = fills(n, 0).filter((p) => /^#[0-9a-f]{2}00[0-9a-f]{2}$/i.test(p.fill))
    expect(front.length).toBeGreaterThanOrEqual(16)
    // top to bottom: the bands nearest the top are the reddest
    const byY = [...front].sort(
      (a, b) =>
        Math.min(...coords(a.d).map((c) => c[1])) - Math.min(...coords(b.d).map((c) => c[1])),
    )
    const red = (fill: string) => parseInt(fill.slice(1, 3), 16)
    expect(red(byY[0]!.fill)).toBeGreaterThan(red(byY[byY.length - 1]!.fill) + 100)
    // the legend shows the middle of the run
    expect(n.swatches[0]!.color.toLowerCase()).toBe('#800080')
  })

  it('runs left to right at 0 degrees, on areas too, and leaves other series alone', () => {
    const model = written({ kind: 'area3D' })
    const before = node(model)
    model.series[1]!.gradFill = grad(0)
    const n = node(model)
    const colours = new Set(n.paths!.map((p) => p.fill))
    expect(colours.size).toBeGreaterThan(new Set(before.paths!.map((p) => p.fill)).size + 10)
    // what the first series draws is what it drew before
    const firstFill = before.paths!.find((p) => /^#/.test(p.fill))!.fill
    expect(n.paths!.filter((p) => p.fill === firstFill).length).toBe(
      before.paths!.filter((p) => p.fill === firstFill).length,
    )
  })

  it('bands tile the face and take the colours in order', () => {
    const cam = stageProjector(resolveView3D('bar', { rAngAx: true }), 10, 10, 10)
    const face: Vec3[] = [
      [0, 0, 0],
      [4, 0, 0],
      [4, 6, 0],
      [0, 6, 0],
    ]
    const g = {
      stops: [
        { pos: 0, color: '#000000' },
        { pos: 1, color: '#ffffff' },
      ],
      angleDeg: 90,
    }
    const bands = gradientBands(face, cam, g, 6)
    expect(bands).toHaveLength(6)
    expect(bands.reduce((a, b) => a + area(b.pts), 0)).toBeCloseTo(24, 6)
    // 90 degrees runs down the face: the first band is the top one
    expect(Math.min(...bands[0]!.pts.map((p) => p[1]))).toBeCloseTo(5, 6)
    expect(bands.map((b) => b.color)).toEqual(
      [1, 3, 5, 7, 9, 11].map((k) => gradientColorAt(g, k / 12)),
    )
    // across: the first band is the left one
    const across = gradientBands(face, cam, { ...g, angleDeg: 0 }, 4)
    expect(Math.max(...across[0]!.pts.map((p) => p[0]))).toBeCloseTo(1, 6)
    expect(gradientColorAt(g, 0.5)).toBe('#808080')
  })

  it('cuts as many bands as the size on screen and the colours ask for', () => {
    const g = (from: string, to: string) => ({
      stops: [
        { pos: 0, color: from },
        { pos: 1, color: to },
      ],
      angleDeg: 90,
    })
    // a band every two px
    expect(gradientBandCount(g('#000000', '#ffffff'), 60, 96)).toBe(30)
    // no more bands than colours three levels apart
    expect(gradientBandCount(g('#000000', '#1e1e1e'), 400, 96)).toBe(10)
    expect(gradientBandCount(g('#000000', '#ffffff'), 4000, 96)).toBe(85)
    expect(gradientBandCount(g('#000000', '#ffffff'), 4000, 64)).toBe(64)
    expect(gradientBandCount(g('#808080', '#808080'), 400, 96)).toBe(2)
    // a tall column takes many more bands than a low one
    const model = written({ kind: 'bar3D', series: data.series.slice(0, 1) })
    model.series[0]!.gradFill = grad(90)
    const shades = (b: ReturnType<typeof boxOf>) =>
      new Set(fills(node(model, b), 0).map((p) => p.fill)).size
    expect(shades(boxOf(900, 600))).toBeGreaterThan(120)
    expect(shades(boxOf(900, 600))).toBeGreaterThan(shades(boxOf(150, 100)) * 2)
  })

  it('a face with a dip is banded column by column over one run', () => {
    const cam = stageProjector(resolveView3D('bar', { rAngAx: true }), 10, 10, 10)
    const g = {
      stops: [
        { pos: 0, color: '#000000' },
        { pos: 1, color: '#ffffff' },
      ],
      angleDeg: 90,
    }
    const whole: Vec3[] = [
      [0, 8, 0],
      [4, 2, 0],
      [8, 8, 0],
      [8, 0, 0],
      [0, 0, 0],
    ]
    const left: Vec3[] = [
      [0, 8, 0],
      [4, 2, 0],
      [4, 0, 0],
      [0, 0, 0],
    ]
    const bands = gradientBands(left, cam, g, 8, undefined, whole)
    // the piece takes the bands of the whole face's height, top band first
    expect(bands).toHaveLength(8)
    expect(bands.reduce((a, b) => a + area(b.pts), 0)).toBeCloseTo(20, 6)
    expect(bands[0]!.color).toBe(gradientColorAt(g, 1 / 16))
    // an area with a dip: every band of its front face is a convex piece (no sliver edges)
    const model = written({ kind: 'area3D', series: data.series.slice(0, 1) })
    model.series[0]!.gradFill = grad(90)
    for (const p of node(model).paths!.filter((q) => /^#[0-9a-f]{2}00[0-9a-f]{2}$/i.test(q.fill))) {
      const pts = coords(p.d)
      let sign = 0
      pts.forEach((a, i) => {
        const b = pts[(i + 1) % pts.length]!
        const c = pts[(i + 2) % pts.length]!
        const turn = (b[0] - a[0]) * (c[1] - b[1]) - (b[1] - a[1]) * (c[0] - b[0])
        if (Math.abs(turn) < 1e-3) return
        expect(sign === 0 || Math.sign(turn) === sign).toBe(true)
        sign = Math.sign(turn)
      })
    }
  })
})

describe('the title of the series axis', () => {
  const xml = buildChartSpaceXml({ kind: 'bar3DStandard', gridlines: true, ...data })
  const titled = xml.replace(
    /(<c:serAx>.*?<c:axPos val="\w+"\/>)/s,
    '$1<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Depth</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>',
  )

  it('is read from c:serAx and drawn right of the series names, level with the middle row', () => {
    expect(titled).not.toBe(xml)
    const model = parseChartXml(titled)!
    expect(model.serAxis?.title).toBe('Depth')
    const n = node(model)
    const plain = node(parseChartXml(xml)!)
    const title = n.labels.find((l) => l.text === 'Depth')!
    expect(title.rotationDeg).toBeUndefined()
    const names = ['S1', 'S2', 'S3'].map(
      (name) => n.labels.filter((l) => l.text === name).sort((a, b) => b.x - a.x)[0]!,
    )
    for (const name of names)
      expect(title.x).toBeGreaterThan(
        name.x +
          metrics.measure(name.text, {
            fontFamily: 'Calibri',
            fontSizePx: name.fontSizePx,
            bold: false,
            italic: false,
          }),
      )
    expect(
      Math.abs(title.y + title.fontSizePx / 2 - (names[1]!.y + names[1]!.fontSizePx / 2)),
    ).toBeLessThan(title.fontSizePx)
    expect(
      title.x +
        metrics.measure('Depth', {
          fontFamily: 'Calibri',
          fontSizePx: title.fontSizePx,
          bold: false,
          italic: false,
        }),
    ).toBeLessThanOrEqual(box.w)
    // the stage gives up the room the title takes
    const right = (m: ChartRenderNode) => Math.max(...m.gridLines.map((g) => Math.max(g.x1, g.x2)))
    expect(right(n)).toBeLessThan(right(plain) - 10)
    expect(plain.labels.some((l) => l.text === 'Depth')).toBe(false)
  })

  it('is not drawn where the series stand in one row', () => {
    const one = buildChartSpaceXml({ kind: 'bar3D', gridlines: true, ...data })
    expect(parseChartXml(one)!.serAxis).toBeUndefined()
  })
})

describe('crowded category labels on the stage', () => {
  const long = Array.from({ length: 14 }, (_, i) => `Category number ${i + 1} of many`)
  const many = {
    categories: long,
    series: data.series.map((s, k) => ({
      name: s.name,
      values: long.map((_, i) => 1 + ((i * (k + 2)) % 5)),
    })),
  }
  const catLabels = (n: ChartRenderNode) => n.labels.filter((l) => /^Category/.test(l.text))

  it('turned labels that would still overlap are thinned to every n-th', () => {
    const small = node(written({ ...many }), boxOf(200, 160))
    const drawn = catLabels(small)
    expect(drawn.length).toBeGreaterThan(1)
    expect(drawn.length).toBeLessThan(14)
    expect(drawn.every((l) => l.rotationDeg)).toBe(true)
    // the first is kept and the rest are evenly spaced
    const xs = drawn.map((l) => l.x)
    const steps = xs.slice(1).map((x, i) => x - xs[i]!)
    for (const s of steps) expect(s).toBeCloseTo(steps[0]!, 3)
    expect(steps[0]!).toBeGreaterThanOrEqual(small.labels[0]!.fontSizePx)
    // a wide frame keeps them all
    expect(catLabels(node(written({ ...many }), boxOf(1200, 500)))).toHaveLength(14)
  })

  it('a skip the file sets is kept as it is', () => {
    const model = written({ ...many })
    model.catAxis = { ...model.catAxis, tickLblSkip: 1 }
    expect(catLabels(node(model, boxOf(200, 160)))).toHaveLength(14)
  })

  it('names beside horizontal bars wrap inside their gutter or are thinned', () => {
    const few = {
      categories: ['A very long category name that cannot fit beside the bars', 'B', 'C'],
      series: data.series.map((s) => ({ name: s.name, values: s.values.slice(0, 3) })),
    }
    const n = node(written({ ...few, barDir: 'bar' }))
    const lines = n.labels.filter((l) => /very|long|category|name|cannot|beside/i.test(l.text))
    expect(lines.length).toBeGreaterThan(1)
    for (const l of lines) expect(l.x).toBeGreaterThanOrEqual(0)
    const crowded = catLabels(node(written({ ...many, barDir: 'bar' }), boxOf(300, 200)))
    expect(crowded.length).toBeLessThan(14)
    const ys = crowded.map((l) => l.y).sort((a, b) => a - b)
    for (let i = 1; i < ys.length; i++)
      expect(ys[i]! - ys[i - 1]!).toBeGreaterThanOrEqual(crowded[0]!.fontSizePx)
  })
})

describe('the data table under the stage', () => {
  it.each([
    ['bar3D', undefined],
    ['bar3DStandard', undefined],
    ['area3DStacked', undefined],
    ['line3D', undefined],
    ['bar3D', 'bar'],
  ] as const)('%s %s', (kind, barDir) => {
    const opts: Opts = { kind, legendPos: 'none', ...(barDir ? { barDir } : {}) }
    const without = node(written(opts))
    const model = written({ ...opts, dataTable: true })
    expect(model.dataTable).toBeDefined()
    const n = node(model)
    // one row per series under everything the stage draws, inside the frame
    const stageBottom = bottomOf(n)
    // the key column is on the left; a series axis has its names on the right
    const names = n.labels.filter(
      (l) => /^S[123]$/.test(l.text) && l.y > stageBottom && l.x < box.w / 3,
    )
    expect(names.map((l) => l.text)).toEqual(['S1', 'S2', 'S3'])
    for (const l of names) expect(l.y + l.fontSizePx).toBeLessThanOrEqual(box.h)
    const cells = n.labels.filter((l) => l.y > stageBottom && /^\d+(\.\d+)?$/.test(l.text))
    expect(cells.length).toBeGreaterThanOrEqual(12)
    expect(n.gridLines.filter((g) => g.y1 >= stageBottom).length).toBeGreaterThanOrEqual(6)
    // the stage gave up the room the table takes
    expect(stageBottom).toBeLessThan(bottomOf(without))
    // a cell stands under its category
    if (!barDir) {
      const cat = n.labels.find((l) => l.text === 'C2')!
      const cell = n.labels.find((l) => l.text === '2.5' && l.y > stageBottom)!
      const centre = (l: typeof cat) =>
        l.x +
        metrics.measure(l.text, {
          fontFamily: 'Calibri',
          fontSizePx: l.fontSizePx,
          bold: false,
          italic: false,
        }) /
          2
      expect(Math.abs(centre(cat) - centre(cell))).toBeLessThan(6)
    }
  })
})
