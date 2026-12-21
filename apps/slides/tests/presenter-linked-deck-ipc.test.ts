import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest'

const handlers = new Map<string, (...args: never[]) => unknown>()
const AUDIENCE = 2

vi.mock('electron', () => ({
  app: {
    getPath: () => tmpdir(),
    getName: () => 'slides-test',
    getVersion: () => '0',
    whenReady: () => Promise.resolve(),
  },
  dialog: { showMessageBox: async () => ({ response: 0, checkboxChecked: false }) },
  clipboard: { writeBuffer: () => {} },
  ipcMain: {
    handle: (channel: string, fn: (...args: never[]) => unknown) => handlers.set(channel, fn),
    on: () => {},
    removeHandler: () => {},
  },
  BrowserWindow: class {
    static fromWebContents = () => null
    static getAllWindows = () => []
    static getFocusedWindow = () => null
    webContents = { id: AUDIENCE, isDestroyed: () => false, send: () => {} }
    isDestroyed = () => false
    isFullScreen = () => false
    isSimpleFullScreen = () => false
    setBounds() {}
    showInactive() {}
    setFullScreen() {}
    setSimpleFullScreen() {}
    removeListener() {}
    close() {}
    once() {}
    on() {}
    loadURL() {}
  },
  screen: {
    getPrimaryDisplay: () => ({ id: 1, bounds: { x: 0, y: 0, width: 800, height: 600 } }),
    getAllDisplays: () => [
      { id: 1, bounds: { x: 0, y: 0, width: 800, height: 600 } },
      { id: 2, bounds: { x: 800, y: 0, width: 800, height: 600 } },
    ],
    getDisplayMatching: () => ({ id: 1, bounds: { x: 0, y: 0, width: 800, height: 600 } }),
    on: () => {},
  },
  webContents: { getAllWebContents: () => [], fromId: () => ({ send: () => {} }) },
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
  createBlankPptx,
  duplicateSlide,
  openPptx,
  savePptx,
  setSlideNotes,
} from '@genoffice/pptx-engine'
import { registerSlidesIpc } from '../src/main/slides-main'
import { sessions } from '../src/main/session-state'
import type { LinkedDeck } from '../src/shared/ipc'
import type { RenderSlide } from '@genoffice/pptx-render'

const PRESENTER = 1
const call = (id: number, channel: string, ...args: unknown[]): any =>
  (handlers.get(channel) as (...args: unknown[]) => unknown)(
    { sender: { id, once: () => {}, isDestroyed: () => false, send: () => {}, focus: () => {} } },
    ...args,
  )
const slidesOf = async (id: number): Promise<number> =>
  ((await call(id, 'slides:get-render-slides')) as RenderSlide[]).length

describe('a linked presentation played from Presenter View', () => {
  let dir: string
  beforeAll(async () => {
    registerSlidesIpc()
    await new Promise<void>((resolve) => setImmediate(resolve))
    dir = await mkdtemp(join(tmpdir(), 'presenter-linked-'))
    const other = await openPptx(await createBlankPptx())
    duplicateSlide(other, 0)
    duplicateSlide(other, 0)
    setSlideNotes(other, 1, 'notes of two')
    await writeFile(join(dir, 'other.pptx'), await savePptx(other))
    sessions.clear()
    sessions.set(PRESENTER, {
      path: join(dir, 'deck.pptx'),
      fitWidthPx: 1280,
      undoStack: [],
      redoStack: [],
      opened: await openPptx(await createBlankPptx()),
    })
  })
  afterAll(() => rm(dir, { recursive: true, force: true }))

  it('is what the audience window reads while it plays, and the editor window keeps its own deck', async () => {
    expect(await call(PRESENTER, 'slides:presenter-start')).toEqual({ audience: true })
    expect(await slidesOf(AUDIENCE)).toBe(1)

    const labels = { ask: '{name}', warn: '', open: '', cancel: '', missing: '', blocked: '' }
    const deck: LinkedDeck = await call(
      PRESENTER,
      'slides:open-linked-deck',
      { target: 'other.pptx', slide: 2 },
      labels,
    )
    expect(deck.slides).toHaveLength(3)
    expect(deck.startAt).toBe(1)
    expect(deck.notes?.map((n) => n.text)).toEqual(['', 'notes of two', ''])
    // handed over but not playing yet: the audience still reads the calling deck
    expect(await slidesOf(AUDIENCE)).toBe(1)

    expect(await call(PRESENTER, 'slides:activate-linked-deck')).toBe(true)
    expect(await slidesOf(AUDIENCE)).toBe(3)
    expect(await slidesOf(PRESENTER)).toBe(1)

    await call(PRESENTER, 'slides:close-linked-deck')
    expect(await slidesOf(AUDIENCE)).toBe(1)
  })
})
