/** A chart inside a group is edited through the real main-process handlers, where it is. */
import { tmpdir } from 'node:os'
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'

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

import {
  addChart,
  addElement,
  createBlankPptx,
  groupElements,
  openPptx,
  savePptx,
  type GroupElement,
} from '@genoffice/pptx-engine'
import type { ChartRenderNode, GroupRenderNode, RenderSlide } from '@genoffice/pptx-render'
import { registerSlidesIpc } from '../src/main/slides-main'
import { sessions, type Session } from '../src/main/session-state'
import type { ActionCtx } from '../src/renderer/action-context'
import { onEditChart, openChartDataDialog } from '../src/renderer/style-actions'
import { findMember } from '../src/renderer/group-members'

const WC = 1
const M = 914400
const event = { sender: { id: WC } } as never
const DATA = { categories: ['A', 'B'], series: [{ name: 'East', values: [1, 2] }] }

function ipc<T>(channel: string, ...args: unknown[]): Promise<T> {
  const fn = handlers.get(channel)
  if (!fn) throw new Error(`handler not registered: ${channel}`)
  return Promise.resolve((fn as (...a: unknown[]) => unknown)(event, ...args)) as Promise<T>
}

let session: Session
const top = () => session.opened.deck.slides[0]!.elements.find((e) => e.type === 'group')!
/** the chart, two groups deep */
const chartEl = () =>
  ((top() as GroupElement).children.find((c) => c.type === 'group') as GroupElement).children.find(
    (c) => c.type === 'chart',
  )!
const chartNode = (slide: RenderSlide, id: string) =>
  findMember(slide.nodes.find((n) => n.type === 'group') as GroupRenderNode, id)!
    .node as ChartRenderNode

beforeAll(() => {
  registerSlidesIpc()
})

beforeEach(async () => {
  const made = await openPptx(await createBlankPptx())
  const slide = made.deck.slides[0]!
  for (const x of [0, M]) addElement(slide, { kind: 'rect', offset: { x, y: 0, cx: M, cy: M } })
  addChart(made, 0, { kind: 'bar', ...DATA, offset: { x: 2 * M, y: M, cx: 4 * M, cy: 3 * M } })
  const [, b, chart] = made.deck.slides[0]!.elements
  groupElements(made, 0, [b!.id, chart!.id])
  const flat = await openPptx(await savePptx(made))
  const s = flat.deck.slides[0]!
  // a group inside a group, as a file from PowerPoint can hold one
  const [shape, grp] = s.elements
  const nested =
    '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="90" name="Outer"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${6 * M}" cy="${4 * M}"/>` +
    `<a:chOff x="0" y="0"/><a:chExt cx="${6 * M}" cy="${4 * M}"/></a:xfrm></p:grpSpPr>` +
    shape!.anchor.originalXml +
    grp!.anchor.originalXml +
    '</p:grpSp>'
  const JSZip = (await import('jszip')).default
  const zip = await JSZip.loadAsync(await savePptx(flat))
  const path = 'ppt/slides/slide1.xml'
  const source = await zip.file(path)!.async('string')
  const from = source.indexOf(shape!.anchor.originalXml)
  const to = source.lastIndexOf('</p:spTree>')
  zip.file(path, source.slice(0, from) + nested + source.slice(to))
  sessions.clear()
  session = {
    path: '',
    fitWidthPx: 1280,
    undoStack: [],
    redoStack: [],
    opened: await openPptx(await zip.generateAsync({ type: 'uint8array' })),
  }
  sessions.set(WC, session)
})

type Edited = { slide: RenderSlide; sourceId: string | null; groupId?: string } | null

describe('a chart that is a member of a group', () => {
  it('is edited in one undo step and stays the member it was', async () => {
    const before = top().anchor.originalXml
    const data = await ipc<{ series: unknown[] } | null>(
      'slides:get-chart-data',
      0,
      chartEl().id,
      top().id,
    )
    expect(data!.series).toEqual(DATA.series)
    expect(await ipc('slides:get-chart-data', 0, chartEl().id)).toBeNull()

    const edited = await ipc<Edited>('slides:edit-chart', {
      slideIndex: 0,
      sourceId: chartEl().id,
      groupId: top().id,
      title: 'Sales',
      legendPos: 'none',
    })
    expect(edited!.groupId).toBe(top().id)
    expect(edited!.sourceId).toBe(chartEl().id)
    expect(chartNode(edited!.slide, edited!.sourceId!).styleInfo?.title).toBe('Sales')
    expect(top().anchor.originalXml).toBe(before)
    expect(session.undoStack).toHaveLength(1)

    const undone = (await ipc<RenderSlide[]>('slides:undo'))[0]!
    expect(chartNode(undone, chartEl().id).styleInfo?.title).toBeUndefined()
    expect(top().anchor.originalXml).toBe(before)
    const redone = (await ipc<RenderSlide[]>('slides:redo'))[0]!
    expect(chartNode(redone, chartEl().id).styleInfo?.title).toBe('Sales')
  })

  it('is not reached without its group', async () => {
    const edited = await ipc<Edited>('slides:edit-chart', {
      slideIndex: 0,
      sourceId: chartEl().id,
      title: 'Sales',
    })
    expect(edited).toBeNull()
    expect(session.undoStack).toHaveLength(0)
  })
})

describe('the chart commands with a chart member selected', () => {
  afterEach(() => vi.unstubAllGlobals())

  it('name its group, and keep it the selected member of the entered group', async () => {
    const editChart = vi.fn(async () => ({ slide: { nodes: [] }, sourceId: 'c2', groupId: 'g2' }))
    const getChartData = vi.fn(async () => ({ kind: 'bar' }))
    vi.stubGlobal('window', { slidesApi: { editChart, getChartData } })
    const ctx = {
      current: 3,
      selectedNode: { type: 'chart', sourceId: 'c1' },
      groupIdOf: (id: string) => (id === 'c1' ? 'g1' : undefined),
      applySlide: vi.fn(),
      setSelectedIds: vi.fn(),
      setEnteredGroupId: vi.fn(),
      setChartDataDialogInit: vi.fn(),
      setChartDataDialogOpen: vi.fn(),
    } as unknown as ActionCtx
    expect(await onEditChart(ctx, { title: 'T' })).toBe('c2')
    expect(editChart).toHaveBeenCalledWith({
      title: 'T',
      slideIndex: 3,
      sourceId: 'c1',
      groupId: 'g1',
    })
    expect(ctx.setEnteredGroupId).toHaveBeenCalledWith('g2')
    expect(ctx.setSelectedIds).toHaveBeenCalledWith(['c2'])

    await openChartDataDialog(ctx)
    expect(getChartData).toHaveBeenCalledWith(3, 'c1', 'g1')
    expect(ctx.setChartDataDialogOpen).toHaveBeenCalledWith(true)
  })
})
