/** Inserting and editing each of the newer chart kinds is undone and redone through the real main-process handlers. */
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
import { chartSampleData, type ChartPresetDef } from '../src/renderer/insert-presets'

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
const parts = () => [...session.opened.archive.entries.keys()].sort()
const charts = (slides: RenderSlide[] | null) =>
  (slides?.[0]?.nodes ?? []).filter((n): n is ChartRenderNode => n.type === 'chart')
const kindOf = (node: ChartRenderNode | undefined) =>
  node?.styleInfo?.presetKind ?? node?.styleInfo?.kind

const add = (kind: ChartPresetDef['kind']) =>
  ipc<Added | null>('slides:add-chart', {
    slideIndex: 0,
    kind,
    ...chartSampleData(kind),
    xPx: 40,
    yPx: 40,
    wPx: 600,
    hPx: 360,
    fitWidthPx: 1280,
  })

const KINDS: Array<ChartPresetDef['kind']> = [
  'treemap',
  'sunburst',
  'histogram',
  'pareto',
  'boxWhisker',
  'waterfall',
  'funnel',
  'barStacked',
  'barHPercentStacked',
  'lineStackedMarkers',
  'areaPercentStacked',
  'bubble',
  'stockHLC',
  'stockOHLC',
  'surface3D',
  'surfaceWireframe3D',
  'contour',
  'contourWireframe',
]

describe('undo and redo of the newer chart kinds', () => {
  it.each(KINDS)('%s: the insert and a title edit each undo and redo as one step', async (kind) => {
    const before = parts()
    const added = (await add(kind))!
    expect(kindOf(charts([added.slide])[0])).toBe(kind)
    expect(session.undoStack).toHaveLength(1)
    const inserted = parts()
    expect(inserted.length).toBeGreaterThan(before.length)

    const edited = await ipc<{ slide: RenderSlide; sourceId: string | null } | null>(
      'slides:edit-chart',
      { slideIndex: 0, sourceId: added.sourceId, title: 'Edited' },
    )
    expect(charts([edited!.slide])[0]!.styleInfo?.title).toBe('Edited')
    expect(session.undoStack).toHaveLength(2)

    // the title edit goes first, the chart stays the kind it was inserted as
    const untitled = charts(await ipc<RenderSlide[]>('slides:undo'))
    expect(untitled.map(kindOf)).toEqual([kind])
    expect(untitled[0]!.styleInfo?.title).toBeUndefined()
    // then the chart, with every part it brought into the package
    expect(charts(await ipc<RenderSlide[]>('slides:undo'))).toHaveLength(0)
    expect(parts()).toEqual(before)
    expect(await ipc('slides:undo')).toBeNull()

    expect(charts(await ipc<RenderSlide[]>('slides:redo')).map(kindOf)).toEqual([kind])
    expect(parts()).toEqual(inserted)
    const redone = charts(await ipc<RenderSlide[]>('slides:redo'))
    expect(redone.map(kindOf)).toEqual([kind])
    expect(redone[0]!.styleInfo?.title).toBe('Edited')
    expect(await ipc('slides:redo')).toBeNull()
  })

  it('a recoloured data point and a recoloured series each undo on their own', async () => {
    const added = (await add('bar'))!
    const data = (sourceId: string) =>
      ipc<{ pointColors: unknown[]; seriesColors: unknown[] }>('slides:get-chart-data', 0, sourceId)
    const point = await ipc<{ sourceId: string }>('slides:edit-chart', {
      slideIndex: 0,
      sourceId: added.sourceId,
      pointColors: { 0: { 2: '#FF0000' } },
    })
    const series = await ipc<{ sourceId: string }>('slides:edit-chart', {
      slideIndex: 0,
      sourceId: point.sourceId,
      seriesColors: { 1: '#00AA00' },
    })
    const both = await data(series.sourceId)
    expect(both.pointColors[0]).toEqual([undefined, undefined, '#FF0000'])
    expect(both.seriesColors).toEqual([undefined, '#00AA00', undefined])

    const idOf = (slides: RenderSlide[]) => charts(slides)[0]!.sourceId
    const afterOne = await data(idOf(await ipc<RenderSlide[]>('slides:undo')))
    expect(afterOne.seriesColors).toEqual([undefined, undefined, undefined])
    expect(afterOne.pointColors[0]).toEqual([undefined, undefined, '#FF0000'])
    const afterTwo = await data(idOf(await ipc<RenderSlide[]>('slides:undo')))
    expect(afterTwo.pointColors[0]).toBeUndefined()
    const redone = await data(idOf(await ipc<RenderSlide[]>('slides:redo')))
    expect(redone.pointColors[0]).toEqual([undefined, undefined, '#FF0000'])
  })

  it('the column shape of one 3-D series is set, read back, undone and redone', async () => {
    const added = (await add('bar3D'))!
    const shapes = async (sourceId: string) =>
      (await ipc<{ seriesShapes?: string[] }>('slides:get-chart-data', 0, sourceId)).seriesShapes
    const idOf = (slides: RenderSlide[]) => charts(slides)[0]!.sourceId
    expect(await shapes(added.sourceId)).toEqual(['box', 'box', 'box'])

    const edited = (await ipc<{ slide: RenderSlide; sourceId: string }>('slides:edit-chart', {
      slideIndex: 0,
      sourceId: added.sourceId,
      seriesShapes: { 1: 'cylinder' },
    }))!
    expect(await shapes(edited.sourceId)).toEqual(['box', 'cylinder', 'box'])
    expect(kindOf(charts([edited.slide])[0])).toBe('bar3D')
    expect(session.undoStack).toHaveLength(2)

    const undone = await ipc<RenderSlide[]>('slides:undo')
    expect(await shapes(idOf(undone))).toEqual(['box', 'box', 'box'])
    const redone = await ipc<RenderSlide[]>('slides:redo')
    expect(await shapes(idOf(redone))).toEqual(['box', 'cylinder', 'box'])

    // a flat chart has no column shape to offer
    const flat = (await add('bar'))!
    expect(await shapes(flat.sourceId)).toBeUndefined()
  })

  it('a bubble chart lists its size column under its own header', async () => {
    const added = (await add('bubble'))!
    const data = await ipc<{ series: Array<{ name: string }>; sizeRows: number[] }>(
      'slides:get-chart-data',
      0,
      added.sourceId,
    )
    expect(data.series.map((s) => s.name)).toEqual(
      chartSampleData('bubble').series.map((s) => s.name),
    )
    expect(data.series[1]!.name).not.toBe('')
    expect(data.sizeRows).toEqual([1])
  })
})
