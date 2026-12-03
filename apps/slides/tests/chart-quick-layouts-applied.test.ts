/** Each Quick Layout, applied through the real main-process handlers: what the chart then is, what is drawn, and that it is one undo step. */
import { tmpdir } from 'node:os'
import { beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'

const handlers = new Map<string, (...args: never[]) => unknown>()

vi.mock('electron', () => ({
  app: {
    getPath: () => tmpdir(),
    getName: () => 'slides-test',
    getVersion: () => '0',
    whenReady: () => Promise.resolve(),
  },
  dialog: {},
  clipboard: { writeBuffer: () => {} },
  ipcMain: {
    handle: (channel: string, fn: (...args: never[]) => unknown) => handlers.set(channel, fn),
    on: () => {},
    removeHandler: () => {},
  },
  BrowserWindow: class {},
  webContents: { getAllWebContents: () => [], fromId: () => null },
  Menu: { buildFromTemplate: () => ({}), setApplicationMenu: () => {} },
  session: {
    defaultSession: { protocol: { handle: () => {} }, setDisplayMediaRequestHandler: () => {} },
  },
  nativeImage: {},
  shell: {},
  desktopCapturer: { getSources: async () => [] },
  WebContentsView: class {},
}))
vi.mock('../src/main/shaped-metrics', () => ({
  shapedMetricsReady: async () => {},
  refineComplexWidths: async () => {},
  complexScriptOf: () => null,
  initShapedMetrics: () => {},
  gtMeasure: (t: string) => ({ width: t.length * 8 }),
  shapedFamily: () => null,
  shapedMeasure: () => ({ width: 0 }),
}))

import { createBlankPptx, openPptx } from '@genoffice/pptx-engine'
import type { ChartRenderNode, RenderSlide } from '@genoffice/pptx-render'
import { registerSlidesIpc } from '../src/main/slides-main'
import { sessions, type Session } from '../src/main/session-state'
import {
  chartInsertDefaults,
  chartSampleData,
  type ChartPresetDef,
} from '../src/renderer/insert-presets'
import {
  quickLayoutActive,
  quickLayoutOp,
  quickLayoutsFor,
} from '../src/renderer/chart-quick-layouts'

const WC = 1
const event = { sender: { id: WC } } as never

function ipc<T>(channel: string, ...args: unknown[]): Promise<T> {
  const fn = handlers.get(channel)
  if (!fn) throw new Error(`handler not registered: ${channel}`)
  return Promise.resolve((fn as (...a: unknown[]) => unknown)(event, ...args)) as Promise<T>
}

let session: Session

beforeAll(() => {
  registerSlidesIpc()
})

beforeEach(async () => {
  sessions.clear()
  session = {
    path: '',
    fitWidthPx: 1280,
    undoStack: [],
    redoStack: [],
    opened: await openPptx(await createBlankPptx()),
  }
  sessions.set(WC, session)
})

type Added = { slide: RenderSlide; sourceId: string }
const charts = (slides: RenderSlide[] | null) =>
  (slides?.[0]?.nodes ?? []).filter((n): n is ChartRenderNode => n.type === 'chart')

const add = (kind: ChartPresetDef['kind']) =>
  ipc<Added | null>('slides:add-chart', {
    slideIndex: 0,
    kind,
    // as the ribbon inserts it
    ...chartInsertDefaults(kind, chartSampleData(kind), 'Chart Title'),
    ...chartSampleData(kind),
    xPx: 40,
    yPx: 40,
    wPx: 600,
    hPx: 360,
    fitWidthPx: 1280,
  })

const PLACEHOLDER = { title: 'Chart Title', axisTitle: 'Axis Title' }
type Edited = { slide: RenderSlide; sourceId: string | null } | null
type Applied = { node: ChartRenderNode; sourceId: string }
const apply = async (from: Applied, n: number): Promise<Applied> => {
  const info = from.node.styleInfo ?? null
  const layout = quickLayoutsFor(info).find((l) => l.n === n)!
  const edited = await ipc<Edited>('slides:edit-chart', {
    slideIndex: 0,
    sourceId: from.sourceId,
    ...quickLayoutOp(layout, info, PLACEHOLDER),
  })
  const node = charts([edited!.slide]).find((c) => c.sourceId === edited!.sourceId)!
  return { node, sourceId: edited!.sourceId! }
}
const inserted = async (kind: ChartPresetDef['kind']): Promise<Applied> => {
  const added = (await add(kind))!
  const node = charts([added.slide]).find((n) => n.sourceId === added.sourceId)!
  return { node, sourceId: added.sourceId }
}
const active = (node: ChartRenderNode) =>
  quickLayoutsFor(node.styleInfo ?? null)
    .filter((l) => quickLayoutActive(l, node.styleInfo ?? null))
    .map((l) => l.n)
const numbers = (node: ChartRenderNode) => quickLayoutsFor(node.styleInfo ?? null).map((l) => l.n)
const chartXml = () =>
  Buffer.from(session.opened.archive.entries.get('ppt/charts/chart1.xml')!).toString('utf8')
const upTo = (n: number) => Array.from({ length: n }, (_, i) => i + 1)

const KINDS = [
  ['bar', 11],
  ['barH', 10],
  ['lineNoMarkers', 12],
  ['pie', 7],
] as const

describe('a chart inserted from the ribbon', () => {
  it('has the title, legend, gridlines and bar spacing PowerPoint gives a new one', async () => {
    const column = await inserted('bar')
    expect(column.node.styleInfo).toMatchObject({
      title: 'Chart Title',
      legendPos: 'b',
      gridlines: true,
      dataLabels: false,
      gapWidthPct: 219,
      overlapPct: -27,
    })
    expect(chartXml()).toContain('<c:gapWidth val="219"/><c:overlap val="-27"/>')
    // a new chart is in none of its layouts until one is picked, except where a layout is the new chart
    expect(active(column.node)).toEqual([])
  })

  it('a bar chart, a line chart and a pie take theirs', async () => {
    const bar = await inserted('barH')
    expect(bar.node.styleInfo).toMatchObject({
      title: 'Chart Title',
      gridlines: true,
      gapWidthPct: 182,
    })
    expect(bar.node.styleInfo?.overlapPct).toBeUndefined()
  })

  it('a new line chart is its own Layout 3, and a new pie has its series name for a title', async () => {
    const line = await inserted('lineNoMarkers')
    expect(line.node.styleInfo).toMatchObject({
      title: 'Chart Title',
      legendPos: 'b',
      gridlines: true,
    })
    expect(active(line.node)).toEqual([3])
  })

  it('a pie is titled by its series, with the legend at the bottom and no labels', async () => {
    const pie = await inserted('pie')
    expect(pie.node.styleInfo).toMatchObject({
      title: chartSampleData('pie').series[0]!.name,
      legendPos: 'b',
      dataLabels: false,
    })
  })

  it('a new area chart has a title, gridlines and tick marks on its category axis', async () => {
    const area = await inserted('area')
    expect(area.node.styleInfo).toMatchObject({
      title: 'Chart Title',
      legendPos: 'b',
      gridlines: true,
      catAxisTickOut: true,
    })
    // which is none of its layouts: all but one take the tick marks off, and that one has no title
    expect(active(area.node)).toEqual([])
  })

  it('a kind whose new chart was not aligned is inserted as before', async () => {
    const radar = await inserted('radar')
    expect(radar.node.styleInfo?.title).toBeUndefined()
  })
})

describe.each(KINDS)('Quick Layouts of a %s chart', (kind, count) => {
  it(`are ${count}, in PowerPoint's order`, async () => {
    expect(numbers((await inserted(kind)).node)).toEqual(upTo(count))
  })

  it.each(upTo(count))(
    'Layout %i is applied whole, marked alone, and undone in one step',
    async (n) => {
      const fresh = await inserted(kind)
      const before = chartXml()
      const { node } = await apply(fresh, n)
      expect(active(node)).toEqual([n])
      expect(session.undoStack).toHaveLength(2)
      await ipc<RenderSlide[]>('slides:undo')
      expect(chartXml()).toBe(before)
    },
  )

  it('each layout is the same whichever layout came before it, and twice is once', async () => {
    const fresh = await inserted(kind)
    const alone = new Map<number, string>()
    for (const n of upTo(count)) {
      await apply(fresh, n)
      alone.set(n, chartXml())
      await ipc<RenderSlide[]>('slides:undo')
    }
    let current = await inserted(kind)
    const second = () =>
      Buffer.from(session.opened.archive.entries.get('ppt/charts/chart2.xml')!).toString('utf8')
    // down the gallery and back up: every layout after every neighbour
    for (const n of [...upTo(count), ...upTo(count).reverse()]) {
      current = await apply(current, n)
      expect(second()).toBe(alone.get(n))
      current = await apply(current, n)
      expect(second()).toBe(alone.get(n))
    }
  })
})

describe('what the layouts write', () => {
  const FLAGS = (val: 0 | 1, ser: 0 | 1 = 0, cat: 0 | 1 = 0, pct: 0 | 1 = 0) =>
    `<c:showLegendKey val="0"/><c:showVal val="${val}"/><c:showCatName val="${cat}"/>` +
    `<c:showSerName val="${ser}"/><c:showPercent val="${pct}"/><c:showBubbleSize val="0"/>`

  it('column 6: value and series name on the last point of each of the three series', async () => {
    await apply(await inserted('bar'), 6)
    const xml = chartXml()
    const point = `<c:dLbls><c:dLbl><c:idx val="3"/>${FLAGS(1, 1)}</c:dLbl>${FLAGS(0)}</c:dLbls>`
    expect(xml.split(point).length - 1).toBe(3)
    expect(xml).toContain(`</c:ser><c:dLbls>${FLAGS(0)}</c:dLbls><c:gapWidth val="150"/><c:axId`)
    expect(xml).not.toContain('<c:legend>')
  })

  it('column 10: the value on the third series alone, inside the end; overlap 40', async () => {
    await apply(await inserted('bar'), 10)
    const xml = chartXml()
    expect(xml.match(/<c:showVal val="1"\/>/g)).toHaveLength(1)
    expect(xml.slice(xml.lastIndexOf('<c:ser>'))).toContain(
      `<c:dLbls><c:dLblPos val="inEnd"/>${FLAGS(1)}</c:dLbls>`,
    )
    expect(xml).toContain('<c:gapWidth val="75"/><c:overlap val="40"/>')
  })

  it('column 8 and 11: tick marks out on the value axis, and in 11 on the category axis too; no overlap', async () => {
    const eight = await apply(await inserted('bar'), 8)
    let xml = chartXml()
    expect(xml).toMatch(/<c:valAx>.*<c:majorTickMark val="out"\/>.*<\/c:valAx>/s)
    expect(xml).not.toMatch(/<c:catAx>.*majorTickMark.*<\/c:catAx>/s)
    expect(xml).toContain('<c:gapWidth val="0"/><c:axId')
    expect(xml).not.toContain('<c:overlap')
    expect(xml).not.toContain('Gridlines')
    await apply(eight, 11)
    xml = chartXml()
    expect(xml.match(/<c:majorTickMark val="out"\/>/g)).toHaveLength(2)
    // no title: the element is gone and the automatic one is switched off
    expect(xml).toContain('<c:chart><c:autoTitleDeleted val="1"/>')
  })

  it('line 6, 7, 8, 10 and 11', async () => {
    let line = await apply(await inserted('lineNoMarkers'), 6)
    expect(
      chartXml().split(`<c:dLbl><c:idx val="3"/><c:dLblPos val="r"/>${FLAGS(1, 1)}</c:dLbl>`),
    ).toHaveLength(4)
    line = await apply(line, 7)
    expect(chartXml()).toContain('<c:dropLines/>')
    expect(chartXml()).not.toContain('<c:showVal val="1"/>')
    line = await apply(line, 8)
    let xml = chartXml()
    expect(xml).toContain(`</c:ser><c:dLbls><c:dLblPos val="ctr"/>${FLAGS(1)}</c:dLbls>`)
    expect(xml).not.toContain('dropLines')
    expect(xml).toMatch(/<c:catAx>.*<c:delete val="0"\/>.*<a:ln><a:noFill\/><\/a:ln>.*<\/c:catAx>/s)
    expect(xml).toMatch(/<c:valAx>.*<c:delete val="1"\/>/s)
    line = await apply(line, 10)
    xml = chartXml()
    expect(xml).toContain('<c:hiLowLines/>')
    expect(xml).not.toContain('<a:noFill/>')
    await apply(line, 11)
    xml = chartXml()
    expect(xml.match(/<c:delete val="1"\/>/g)).toHaveLength(2)
    expect(xml).not.toContain('hiLowLines')
    expect(xml).not.toContain('<c:legend>')
  })

  it('pie 1, 4 and 5: what the labels say, with leader lines on', async () => {
    let pie = await apply(await inserted('pie'), 1)
    const LEADER = '<c:showLeaderLines val="1"/></c:dLbls>'
    expect(chartXml()).toContain(`<c:dLbls>${FLAGS(0, 0, 1, 1)}${LEADER}`)
    pie = await apply(pie, 4)
    expect(chartXml()).toContain(`<c:dLbls>${FLAGS(1, 0, 1)}${LEADER}`)
    expect(chartXml()).toContain('<c:autoTitleDeleted val="1"/>')
    await apply(pie, 5)
    expect(chartXml()).toContain(`<c:dLbls>${FLAGS(0, 0, 1)}${LEADER}`)
  })

  it('bar 5 has the data table and no value axis title', async () => {
    const bar = await apply(await inserted('barH'), 5)
    expect(chartXml()).toContain('<c:dTable>')
    expect(bar.node.styleInfo?.valAxisTitle).toBeUndefined()
  })
})

describe('what the layouts draw', () => {
  it('column 5, 7 and 11: the table, minor gridlines, tick marks', async () => {
    const fresh = await inserted('bar')
    const five = await apply(fresh, 5)
    const values = chartSampleData('bar').series.flatMap((s) => s.values.map(String))
    const texts = five.node.labels.map((l) => l.text)
    for (const v of values) expect(texts).toContain(v)
    const seven = await apply(five, 7)
    const eleven = await apply(seven, 11)
    expect(seven.node.gridLines.length).toBeGreaterThan(eleven.node.gridLines.length)
    // tick marks are short lines added to the axes: more of them with the category axis's
    expect(eleven.node.axisLines.length).toBeGreaterThan(seven.node.axisLines.length)
    expect(seven.node.axisLines.length).toBeGreaterThan(fresh.node.axisLines.length)
  })

  it('column 6 and 10: one label per series on its last point; the last series alone', async () => {
    const data = chartSampleData('bar')
    const six = await apply(await inserted('bar'), 6)
    const said = six.node.labels.map((l) => l.text)
    for (const s of data.series) expect(said).toContain(`${s.name}, ${s.values.at(-1)}`)
    expect(said.filter((text) => text.includes(data.series[0]!.name))).toHaveLength(1)
    const ten = await apply(six, 10)
    const shown = ten.node.labels.map((l) => l.text)
    // 4.3 is a value of the first series only, 5 of the third only
    expect(shown).not.toContain('4.3')
    expect(shown.filter((text) => text === '5').length).toBeGreaterThan(0)
    expect(shown.some((text) => text.includes(','))).toBe(false)
  })

  it('line 7, 10 and 11: drop lines, high-low lines, no axes', async () => {
    const fresh = await inserted('lineNoMarkers')
    // drop and high-low lines are the only black lines of the chart
    const vertical = (node: ChartRenderNode) =>
      node.axisLines.filter((l) => l.color === '#000000').length
    expect(vertical(fresh.node)).toBe(0)
    const seven = await apply(fresh, 7)
    expect(vertical(seven.node)).toBe(4)
    const ten = await apply(seven, 10)
    expect(vertical(ten.node)).toBe(4)
    const eleven = await apply(ten, 11)
    expect(eleven.node.axisLines).toHaveLength(0)
    expect(eleven.node.gridLines).toHaveLength(0)
    const categories = chartSampleData('lineNoMarkers').categories
    expect(eleven.node.labels.some((l) => categories.includes(l.text))).toBe(false)
  })

  it('pie 1, 4 and 5: a label on every slice with what the layout names', async () => {
    const data = chartSampleData('pie')
    const one = await apply(await inserted('pie'), 1)
    const first = data.categories[0]!
    const of = (node: ChartRenderNode) =>
      node.labels.map((l) => l.text).filter((x) => x.startsWith(first))
    expect(of(one.node).some((text) => /%$/.test(text))).toBe(true)
    const four = await apply(one, 4)
    expect(of(four.node)).toContain(`${first}, ${data.series[0]!.values[0]}`)
    const five = await apply(four, 5)
    expect(five.node.labels.filter((l) => data.categories.includes(l.text))).toHaveLength(
      data.categories.length,
    )
  })
})

describe('a layout through later edits', () => {
  it('survives a data edit; labels on the last point move to the new last point', async () => {
    const six = await apply(await inserted('bar'), 6)
    const data = await ipc<Edited>('slides:edit-chart', {
      slideIndex: 0,
      sourceId: six.sourceId,
      categories: ['x', 'y'],
      series: [{ name: 'Only', values: [3, 4] }],
    })
    const node = charts([data!.slide])[0]!
    expect(active(node)).toEqual([6])
    expect(chartXml()).toContain('<c:dLbl><c:idx val="1"/>')
    expect(node.labels.map((l) => l.text)).toContain('Only, 4')
  })

  it('stacked columns keep the layout, a line chart is asked for its own gallery', async () => {
    const seven = await apply(await inserted('bar'), 7)
    const stacked = await ipc<Edited>('slides:edit-chart', {
      slideIndex: 0,
      sourceId: seven.sourceId,
      kind: 'barStacked',
    })
    expect(active(charts([stacked!.slide])[0]!)).toEqual([7])
    const line = await ipc<Edited>('slides:edit-chart', {
      slideIndex: 0,
      sourceId: stacked!.sourceId,
      kind: 'lineNoMarkers',
    })
    const node = charts([line!.slide])[0]!
    expect(numbers(node)).toEqual(upTo(12))
    // the column chart's Layout 7 has minor gridlines, which no line layout has
    expect(active(node)).toEqual([])
    const twelve = await apply({ node, sourceId: line!.sourceId! }, 12)
    expect(active(twelve.node)).toEqual([12])
    expect(chartXml()).not.toContain('minorGridlines')
  })

  it('text typed into a title is kept by the next layout that has that title', async () => {
    const nine = await apply(await inserted('bar'), 9)
    const titled = await ipc<Edited>('slides:edit-chart', {
      slideIndex: 0,
      sourceId: nine.sourceId,
      title: 'Sales',
      valAxisTitle: 'Units',
    })
    const moved = await apply({ node: charts([titled!.slide])[0]!, sourceId: titled!.sourceId! }, 5)
    expect(moved.node.styleInfo).toMatchObject({ title: 'Sales', valAxisTitle: 'Units' })
    expect(moved.node.styleInfo?.catAxisTitle).toBeUndefined()
  })
})

describe('kinds whose gallery was not measured', () => {
  // of each kind's own gallery, the layouts that set nothing the kind cannot be given yet
  const OFFERED = [
    ['area', upTo(8)],
    ['areaStacked', upTo(8)],
    ['scatterMarkers', [1, 2, 4, 5, 6, 7, 8, 10, 11]],
    ['scatterStraightMarkers', [1, 2, 4, 5, 6, 7, 8, 10, 11]],
    ['bubble', [1, 2, 4, 5, 6, 7, 8, 10, 11]],
    ['stockHLC', upTo(7)],
    ['stockOHLC', upTo(7)],
    ['comboBarLinePrimary', upTo(11)],
    ['comboBarLineSecondary', upTo(11)],
    ['comboBarLine', upTo(11)],
    ['comboAreaColumn', upTo(11)],
    ['doughnut', upTo(7)],
    ['pie3D', upTo(7)],
    ['bar3D', [1, 3]],
    ['radar', []],
    ['surface3D', []],
    ['contour', []],
    // stacked kinds of the first four families keep the whole gallery
    ['barStacked', upTo(11)],
    ['barPercentStacked', upTo(11)],
    ['barHStacked', upTo(10)],
    ['lineStackedMarkers', upTo(12)],
  ] as const

  /** Every part of a layout, read back from the chart part it was written into */
  function written(xml: string) {
    const count = (re: RegExp) => xml.match(re)?.length ?? 0
    const series = count(/<c:ser>/g)
    const pointLabels = count(/<c:dLbl><c:idx/g)
    const withLabels = count(
      /<c:ser>(?:(?!<\/c:ser>).)*?<c:dLbls>(?:(?!<\/c:ser>).)*?<c:showVal val="1"\/>/gs,
    )
    const plot = xml.replace(/<c:ser>.*?<\/c:ser>/gs, '')
    const shown = (flag: string) => xml.includes(`<c:show${flag} val="1"/>`)
    return {
      title: xml.includes('<c:autoTitleDeleted val="0"/>'),
      legendPos: /<c:legendPos val="(\w+)"\/>/.exec(xml)?.[1] ?? 'none',
      labels:
        pointLabels > 0
          ? pointLabels === series && 'lastPoint'
          : /<c:dLbls>(?:(?!<\/c:dLbls>).)*<c:show(Val|CatName|Percent) val="1"/s.test(plot)
            ? 'all'
            : withLabels === 1
              ? 'lastSeries'
              : withLabels === 0 && null,
      value: shown('Val'),
      seriesName: shown('SerName'),
      categoryName: shown('CatName'),
      percent: shown('Percent'),
      pos: /<c:dLblPos val="(\w+)"\/>/.exec(xml)?.[1],
      axisTitles: count(/>Axis Title</g),
      majorGrids: count(/<c:majorGridlines\/>/g),
      minorGrids: count(/<c:minorGridlines\/>/g),
      hole: /<c:holeSize val="(\d+)"\/>/.exec(xml)?.[1],
      dataTable: xml.includes('<c:dTable>'),
      deletedAxes: count(/<c:delete val="1"\/>/g),
      ticksOut: count(/<c:majorTickMark val="out"\/>/g),
      catAxisLineHidden: /<c:catAx>(?:(?!<\/c:catAx>).)*<a:ln><a:noFill\/>/s.test(xml),
      dropLines: xml.includes('<c:dropLines/>'),
      gap: /<c:gapWidth val="(\d+)"\/>/.exec(xml)?.[1],
    }
  }

  it.each(OFFERED)('%s is offered %j', async (kind, offered) => {
    expect(numbers((await inserted(kind)).node)).toEqual([...offered])
  })

  it.each(OFFERED.filter(([, offered]) => offered.length > 0))(
    '%s: every offered layout is written whole and marked',
    async (kind) => {
      let current = await inserted(kind)
      const bars = /^(bar|combo)/.test(kind)
      // a combo on a secondary axis has a deleted category axis of its own
      const ownDeleted = written(chartXml()).deletedAxes
      for (const layout of quickLayoutsFor(current.node.styleInfo ?? null)) {
        current = await apply(current, layout.n)
        const got = written(chartXml())
        const l = layout.labels
        expect(
          {
            title: got.title,
            legendPos: got.legendPos,
            labels: got.labels,
            value: got.value,
            seriesName: got.seriesName,
            categoryName: got.categoryName,
            percent: got.percent,
            pos: got.pos,
            axisTitles: got.axisTitles,
            majorGrids: got.majorGrids,
            minorGrids: got.minorGrids,
            ...(layout.holeSizePct != null ? { hole: got.hole } : {}),
            dataTable: got.dataTable,
            deletedAxes: got.deletedAxes,
            ticksOut: got.ticksOut,
            catAxisLineHidden: got.catAxisLineHidden,
            dropLines: got.dropLines,
            ...(bars ? { gap: got.gap } : {}),
          },
          `${kind} Layout ${layout.n}`,
        ).toEqual({
          title: layout.title,
          legendPos: layout.legendPos,
          labels: l ? l.on : null,
          value: !!l?.value,
          seriesName: !!l?.seriesName,
          categoryName: !!l?.categoryName,
          percent: !!l?.percent,
          pos: l?.pos,
          axisTitles: Number(layout.catAxisTitle) + Number(layout.valAxisTitle),
          // the value axis's and, on an X Y chart, the X axis's
          majorGrids: Number(layout.gridlines) + Number(!!layout.catGridlines),
          minorGrids: Number(layout.minorGridlines) + Number(!!layout.catMinorGridlines),
          ...(layout.holeSizePct != null ? { hole: String(layout.holeSizePct) } : {}),
          dataTable: layout.dataTable,
          deletedAxes: ownDeleted + Number(layout.valAxisHidden) + Number(layout.catAxisHidden),
          ticksOut: Number(layout.valAxisTickOut) + Number(layout.catAxisTickOut),
          catAxisLineHidden: layout.catAxisLineHidden,
          dropLines: layout.dropLines,
          ...(bars ? { gap: String(layout.gapWidthPct) } : {}),
        })
        expect(active(current.node), `${kind} Layout ${layout.n}`).toEqual([layout.n])
      }
    },
  )

  it('a layout that needs a part the kind cannot be given yet is absent, whatever it also sets', async () => {
    // Layouts 3 and 9 of an X Y chart add a trendline
    const scatter = numbers((await inserted('scatterMarkers')).node)
    expect(scatter).not.toContain(3)
    expect(scatter).not.toContain(9)
    // a 3-D column chart draws neither labels nor axis titles
    expect(numbers((await inserted('bar3D')).node)).toEqual([1, 3])
    // every radar layout takes the line off the category axis, every surface layout sets the series axis
    expect(numbers((await inserted('radar')).node)).toEqual([])
    expect(numbers((await inserted('surface3D')).node)).toEqual([])
  })

  it('labels on part of a chart are written on the series of a scatter, bubble and stock chart too', async () => {
    for (const kind of ['scatterStraightMarkers', 'bubble', 'stockHLC'] as const) {
      const added = (await add(kind))!
      await ipc<Edited>('slides:edit-chart', {
        slideIndex: 0,
        sourceId: added.sourceId,
        dataLabels: true,
        dataLabelSpec: { on: 'lastPoint', value: true, seriesName: true },
      })
      const parts = [...session.opened.archive.entries.keys()].filter((k) =>
        /charts\/chart\d+\.xml$/.test(k),
      )
      const xml = Buffer.from(session.opened.archive.entries.get(parts.at(-1)!)!).toString('utf8')
      expect(xml.match(/<c:dLbl><c:idx/g), kind).toHaveLength(xml.match(/<c:ser>/g)!.length)
      const edited = await ipc<Edited>('slides:edit-chart', {
        slideIndex: 0,
        sourceId: charts((await ipc<RenderSlide[]>('slides:get-render-slides')) ?? []).at(-1)!
          .sourceId,
        dataLabels: true,
        dataLabelSpec: { on: 'lastSeries', value: true },
      })
      const again = Buffer.from(session.opened.archive.entries.get(parts.at(-1)!)!).toString('utf8')
      expect(edited).toBeTruthy()
      expect(again.match(/<c:ser>(?:(?!<\/c:ser>).)*?<c:dLbls>/gs), kind).toHaveLength(1)
    }
  })
})
