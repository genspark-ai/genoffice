// @vitest-environment node
import { EventEmitter } from 'node:events'
import { readFile, rm, stat } from 'node:fs/promises'
import { PDFDocument } from 'pdf-lib'
import type { WebContents } from 'electron'
import { afterEach, expect, it, vi } from 'vitest'
import * as tempPdfs from '../src/main/image-export-pdf'
import { printWindowsPdfParts } from '../src/main/windows-pdf-print'

const viewer = vi.hoisted(() => ({
  load: vi.fn<(file: string) => Promise<void>>(),
  ready: vi.fn(),
  print: vi.fn(),
  destroy: vi.fn(),
}))
vi.mock('electron', async () => {
  const { EventEmitter } = await import('node:events')
  class BrowserWindow extends EventEmitter {
    static fromWebContents = () => null
    isDestroyed = () => false
    loadFile = viewer.load
    destroy = viewer.destroy
    webContents = Object.assign(new EventEmitter(), {
      mainFrame: {
        framesInSubtree: [
          {
            url: 'chrome-extension://mhjfbmdgcfjbbpaeojofohoefgiehjai/index.html',
            executeJavaScript: viewer.ready,
          },
        ],
      },
      session: { setPermissionRequestHandler() {}, webRequest: { onBeforeRequest() {} } },
      setWindowOpenHandler() {},
      print: viewer.print,
    })
  }
  return { BrowserWindow }
})

afterEach(() => {
  vi.restoreAllMocks()
  vi.clearAllMocks()
})

const owner = Object.assign(new EventEmitter(), {
  getTitle: () => 'Print order',
  isDestroyed: () => false,
}) as unknown as WebContents
const paper = { widthTwips: 11906, heightTwips: 16838, deviceName: 'Test queue' }

async function sheet(width: number) {
  const doc = await PDFDocument.create()
  doc.addPage([width, 700])
  return doc.saveAsBase64()
}

it('spools the frozen pages in order once, even when Windows still holds the temp file', async () => {
  let file = ''
  const widths: number[] = []
  viewer.load.mockImplementationOnce(async (path) => {
    file = path
    const doc = await PDFDocument.load(await readFile(path))
    expect(doc.getTitle()).toBe('Print order')
    widths.push(...doc.getPages().map((page) => page.getWidth()))
  })
  viewer.ready.mockResolvedValueOnce('success')
  viewer.print.mockImplementationOnce((_options, done) => done(true, ''))
  vi.spyOn(tempPdfs, 'removeTempPdf').mockRejectedValueOnce(
    Object.assign(new Error('locked'), { code: 'EBUSY' }),
  )
  const warning = vi.spyOn(console, 'warn').mockImplementation(() => {})
  try {
    const result = await printWindowsPdfParts(
      owner,
      [await sheet(220), await sheet(350)],
      { deviceName: '', copies: 2 },
      paper,
    )
    expect(result.ok).toBe(true)
    expect(widths).toEqual([220, 350])
    expect(viewer.print).toHaveBeenCalledExactlyOnceWith(
      expect.objectContaining({ deviceName: 'Test queue', copies: 2, silent: true }),
      expect.any(Function),
    )
    expect(warning).toHaveBeenCalledOnce()
    expect(viewer.destroy).toHaveBeenCalledOnce()
  } finally {
    if (file) await rm(file, { force: true })
  }
})

it('does not submit unreadable output and removes the file after closing the viewer', async () => {
  let file = ''
  viewer.load.mockImplementationOnce(async (path) => {
    file = path
  })
  viewer.ready.mockResolvedValueOnce('failed')
  const result = await printWindowsPdfParts(owner, [await sheet(240)], { deviceName: '' }, paper)
  expect(result).toMatchObject({ ok: false, error: 'Could not load the print document' })
  expect(viewer.print).not.toHaveBeenCalled()
  expect(viewer.destroy).toHaveBeenCalledOnce()
  await expect(stat(file)).rejects.toHaveProperty('code', 'ENOENT')
})
