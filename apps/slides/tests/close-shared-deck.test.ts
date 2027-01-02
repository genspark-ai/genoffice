import { EventEmitter } from 'node:events'
import { tmpdir } from 'node:os'
import { beforeEach, describe, expect, it, vi } from 'vitest'

const showMessageBox = vi.hoisted(() => vi.fn())

vi.mock('electron', () => ({
  app: {
    getPath: () => tmpdir(),
    getName: () => 'slides-test',
    getVersion: () => '0',
    whenReady: () => Promise.resolve(),
  },
  dialog: { showMessageBox },
  clipboard: {},
  ipcMain: { handle: () => {}, on: () => {}, removeHandler: () => {} },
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
// The shaping chain loads a harfbuzz wasm that cannot resolve in the unit-test env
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
import { requestSlidesClose, slidesCloseCancelled } from '../src/main/slides-main'
import { sessions } from '../src/main/session-state'

const CANCEL = 2

function editor(id: number) {
  return Object.assign(new EventEmitter(), { id, isDestroyed: () => false }) as never
}

describe('closing a changed deck that is open in two windows', () => {
  beforeEach(async () => {
    showMessageBox.mockReset().mockResolvedValue({ response: CANCEL })
    const deck = {
      path: '',
      fitWidthPx: 1280,
      undoStack: [],
      redoStack: [],
      metaDirty: true,
      opened: await openPptx(await createBlankPptx()),
    }
    sessions.clear()
    for (const id of [1, 2]) slidesCloseCancelled(id)
    sessions.set(1, deck)
    sessions.set(2, deck)
  })

  it('lets one window go without a prompt', async () => {
    expect(await requestSlidesClose(editor(1))).toBe(true)
    expect(showMessageBox).not.toHaveBeenCalled()
  })

  it('asks in the last window when both close at once', async () => {
    const closes = [requestSlidesClose(editor(1)), requestSlidesClose(editor(2))]
    expect(await Promise.all(closes)).toEqual([true, false])
    expect(showMessageBox).toHaveBeenCalledOnce()
  })

  it('counts on a window again whose close was cancelled', async () => {
    expect(await requestSlidesClose(editor(1))).toBe(true)
    slidesCloseCancelled(1)
    expect(await requestSlidesClose(editor(2))).toBe(true)
    expect(showMessageBox).not.toHaveBeenCalled()
  })
})
