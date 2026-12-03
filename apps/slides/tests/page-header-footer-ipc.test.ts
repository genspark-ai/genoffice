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
// The shaping chain loads a harfbuzz wasm that cannot resolve in the unit-test env;
// nothing measured here renders text.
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
import { formatDateField } from '@genoffice/pptx-render'
import { registerSlidesIpc } from '../src/main/slides-main'
import { sessions, type Session } from '../src/main/session-state'
import type { HandoutPageTexts, NotesPageText, PageHeaderFooter } from '../src/shared/ipc'

const WC = 1
const event = { sender: { id: WC } } as never

function ipc<T>(channel: string, ...args: unknown[]): T {
  const fn = handlers.get(channel)
  if (!fn) throw new Error(`handler not registered: ${channel}`)
  return (fn as (...a: unknown[]) => T)(event, ...args)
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

const NEVER_APPLIED: PageHeaderFooter = { header: null, footer: null, date: null, pageNumber: true }
const SETTINGS: PageHeaderFooter = {
  header: 'Draft',
  footer: 'Acme',
  date: '',
  dateAuto: true,
  pageNumber: true,
}
const byType = (texts: NotesPageText[]) => Object.fromEntries(texts.map((t) => [t.type, t.text]))

describe('Header and Footer > Notes and Handouts through the app', () => {
  it('Apply to All reaches the notes pages and the printed handouts, with today in the date', () => {
    expect(ipc('slides:get-page-header-footer')).toEqual(NEVER_APPLIED)
    expect(ipc<HandoutPageTexts>('slides:handout-page-texts', 1).pages).toEqual([[]])

    expect(ipc('slides:apply-page-header-footer', SETTINGS)).toBe(true)
    expect(ipc('slides:apply-page-header-footer', SETTINGS)).toBe(false)
    expect(ipc<PageHeaderFooter>('slides:get-page-header-footer')).toMatchObject({
      header: 'Draft',
      footer: 'Acme',
      dateAuto: true,
      pageNumber: true,
    })
    const today = formatDateField('datetime1', new Date())
    const [notes] = ipc<NotesPageText[][]>('slides:notes-page-texts', [0])
    expect(byType(notes!)).toEqual({ hdr: 'Draft', dt: today, ftr: 'Acme', sldNum: '1' })
    const handout = ipc<HandoutPageTexts>('slides:handout-page-texts', 2)
    expect(handout.page.cx).toBeGreaterThan(0)
    expect(handout.pages.map(byType)).toEqual([
      { hdr: 'Draft', dt: today, ftr: 'Acme', sldNum: '1' },
      { hdr: 'Draft', dt: today, ftr: 'Acme', sldNum: '2' },
    ])
  })

  it('is one undo step, and comes back with redo', () => {
    ipc('slides:apply-page-header-footer', SETTINGS)
    expect(session.undoStack).toHaveLength(1)
    ipc('slides:undo')
    expect(ipc('slides:get-page-header-footer')).toEqual(NEVER_APPLIED)
    expect(ipc<NotesPageText[][]>('slides:notes-page-texts', [0])).toEqual([[]])
    ipc('slides:redo')
    expect(ipc<PageHeaderFooter>('slides:get-page-header-footer').header).toBe('Draft')
  })
})
