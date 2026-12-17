import { EventEmitter } from 'node:events'
import { beforeEach, describe, expect, it, vi } from 'vitest'

const { written } = vi.hoisted(() => ({ written: [] as Array<{ path: string; bytes: string }> }))

vi.mock('electron', () => ({
  BrowserWindow: class {
    webContents = { printToPDF: async () => Buffer.from('page;') }
    static fromWebContents = () => null
    loadFile = async () => {}
    destroy = () => {}
  },
  dialog: {},
}))
vi.mock('@genoffice/electron-utils', () => ({
  isHeadlessMode: () => true,
  isHiddenExport: () => false,
  showSaveDialogWithMemory: async () => ({ canceled: true }),
}))
vi.mock('../src/main/atomic-write', () => ({
  atomicWriteFile: async (path: string, bytes: Buffer) => {
    written.push({ path, bytes: bytes.toString() })
  },
}))
vi.mock('../src/main/pdf-join', () => ({
  joinPdfs: async (parts: Buffer[]) => Buffer.concat(parts),
}))

import { exportPdf } from '../src/main/pdf-export'

let nextSender = 1
function sender() {
  const contents = new EventEmitter() as EventEmitter & { id: number; isDestroyed(): boolean }
  let destroyed = false
  contents.id = nextSender++
  contents.isDestroyed = () => destroyed
  return {
    event: { sender: contents } as never,
    close: () => {
      destroyed = true
      contents.emit('destroyed')
    },
  }
}

const part = (index: number, count: number) =>
  ({
    fileName: 'Book.pdf',
    html: '<html></html>',
    landscape: false,
    pageSize: 'A4',
    margins: { top: 0, bottom: 0, left: 0, right: 0 },
    scale: 1,
    outPath: '/tmp/Book.pdf',
    part: { id: 'job', index, count },
  }) as never

describe('a PDF export sent in parts (main process)', () => {
  beforeEach(() => {
    written.length = 0
  })

  it('writes the joined PDF once, when the last part arrives', async () => {
    const { event } = sender()
    expect(await exportPdf(event, part(0, 2))).toEqual({ canceled: false, path: '/tmp/Book.pdf' })
    expect(written).toEqual([])
    expect(await exportPdf(event, part(1, 2))).toEqual({ canceled: false, path: '/tmp/Book.pdf' })
    expect(written).toEqual([{ path: '/tmp/Book.pdf', bytes: 'page;page;' }])
  })

  it('drops the parts printed so far when the window closes between two parts', async () => {
    const { event, close } = sender()
    await exportPdf(event, part(0, 3))
    close()
    // nothing is left for a later part to continue
    await expect(exportPdf(event, part(1, 3))).rejects.toThrow('out of order')
    expect(written).toEqual([])
  })

  it('does not keep a part that finished printing after the window closed', async () => {
    const { event, close } = sender()
    const first = exportPdf(event, part(0, 3))
    close()
    expect(await first).toEqual({ canceled: true })
    await expect(exportPdf(event, part(1, 3))).rejects.toThrow('out of order')
  })
})
