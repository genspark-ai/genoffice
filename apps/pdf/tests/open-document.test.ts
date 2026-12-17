import { describe, expect, it, vi } from 'vitest'
import { PDF_READ_CHUNK_BYTES } from '../src/shared/ipc'
import { FileRangeTransport } from '../src/renderer/open-document'

const SIZE = PDF_READ_CHUNK_BYTES * 2 + 100

function fileApi(stamp: { fileSize: number; mtimeMs: number }) {
  const calls: [number, number][] = []
  const paths: string[] = []
  return {
    calls,
    paths,
    stamp,
    readFileChunk: async (path: string, start: number, end: number) => {
      paths.push(path)
      calls.push([start, end])
      const data = new Uint8Array(end - start)
      for (let i = 0; i < data.length; i += 4096) data[i] = (start + i) % 251
      return { data, ...stamp }
    },
  }
}

function transport(
  api: ReturnType<typeof fileApi>,
  onStale = vi.fn(),
  path: () => string = () => '/doc.pdf',
) {
  const received: { begin: number; data: Uint8Array }[] = []
  const t = new FileRangeTransport(api, path, SIZE, 1, onStale)
  t.onDataRange = (begin: number, data: Uint8Array) => received.push({ begin, data })
  return { t, received, onStale }
}

const settle = () => new Promise((resolve) => setTimeout(resolve, 0))

describe('FileRangeTransport', () => {
  it('answers a range with exactly its bytes, read in slices the bridge accepts', async () => {
    const api = fileApi({ fileSize: SIZE, mtimeMs: 1 })
    const { t, received } = transport(api)
    t.requestDataRange(50, SIZE - 10)
    await settle()
    expect(api.calls).toEqual([
      [50, 50 + PDF_READ_CHUNK_BYTES],
      [50 + PDF_READ_CHUNK_BYTES, 50 + 2 * PDF_READ_CHUNK_BYTES],
      [50 + 2 * PDF_READ_CHUNK_BYTES, SIZE - 10],
    ])
    expect(received).toHaveLength(1)
    expect(received[0]!.begin).toBe(50)
    expect(received[0]!.data.length).toBe(SIZE - 60)
    expect(received[0]!.data[4096]).toBe((50 + 4096) % 251)
  })

  it('hands nothing over once the file is another one, and says so once', async () => {
    const api = fileApi({ fileSize: SIZE, mtimeMs: 1 })
    const { t, received, onStale } = transport(api)
    t.requestDataRange(0, 100)
    await settle()
    expect(received).toHaveLength(1)
    api.stamp.mtimeMs = 2
    t.requestDataRange(100, 200)
    t.requestDataRange(200, 300)
    await settle()
    expect(received).toHaveLength(1)
    expect(onStale).toHaveBeenCalledTimes(1)
    api.stamp.mtimeMs = 1
    t.requestDataRange(300, 400)
    await settle()
    expect(received).toHaveLength(1)
  })

  it('treats a file that can no longer be read as replaced', async () => {
    const api = fileApi({ fileSize: SIZE, mtimeMs: 1 })
    api.readFileChunk = async () => {
      throw new Error('ENOENT')
    }
    const { t, received, onStale } = transport(api)
    t.requestDataRange(0, 100)
    await settle()
    expect(received).toHaveLength(0)
    expect(onStale).toHaveBeenCalledTimes(1)
  })

  it('reads from wherever the file is at the time of the read', async () => {
    const api = fileApi({ fileSize: SIZE, mtimeMs: 1 })
    const origin = { path: '/doc.pdf' }
    const { t, received, onStale } = transport(api, vi.fn(), () => origin.path)
    t.requestDataRange(0, 10)
    await settle()
    origin.path = '/renamed.pdf'
    t.requestDataRange(10, 20)
    await settle()
    expect(api.paths).toEqual(['/doc.pdf', '/renamed.pdf'])
    expect(received).toHaveLength(2)
    expect(onStale).not.toHaveBeenCalled()
  })
})

describe('openPdfFile', () => {
  const PAGES = 20
  /** each page draws an image of its own, a quarter megabyte the page list does not need */
  async function manyPages(): Promise<Uint8Array> {
    const { PDFDocument, PDFName } = await import('pdf-lib')
    const doc = await PDFDocument.create()
    for (let p = 0; p < PAGES; p++) {
      const page = doc.addPage([400, 600])
      const pixels = new Uint8Array(512 * 512)
      for (let i = 0; i < pixels.length; i++) pixels[i] = (i * 31 + p * 7) % 256
      const image = doc.context.register(
        doc.context.stream(pixels, {
          Type: 'XObject',
          Subtype: 'Image',
          Width: 512,
          Height: 512,
          ColorSpace: 'DeviceGray',
          BitsPerComponent: 8,
        }),
      )
      page.node.set(PDFName.of('Resources'), doc.context.obj({ XObject: { Im0: image } }))
      page.node.set(
        PDFName.of('Contents'),
        doc.context.register(doc.context.stream('q 300 0 0 300 50 150 cm /Im0 Do Q')),
      )
    }
    return doc.save({ useObjectStreams: false })
  }

  function served(bytes: Uint8Array) {
    const stamp = { fileSize: bytes.length, mtimeMs: 1 }
    let read = 0
    return {
      stamp,
      bytesRead: () => read,
      readFileChunk: async (_path: string, start: number, end: number) => {
        read += end - start
        return { data: bytes.slice(start, end), ...stamp }
      },
    }
  }

  it('opens a file without reading all of it', async () => {
    const { openPdfFile } = await import('../src/renderer/open-document')
    const bytes = await manyPages()
    const api = served(bytes)
    const opened = await openPdfFile(api, '/doc.pdf')
    try {
      expect(opened.doc.numPages).toBe(PAGES)
      const page = await opened.doc.getPage(1)
      expect((await page.getOperatorList()).fnArray.length).toBeGreaterThan(0)
      expect(api.bytesRead()).toBeLessThan(bytes.length)
    } finally {
      opened.close()
    }
  })

  it('says so when the file is replaced while its pages are still being read', async () => {
    const { openPdfFile, StaleSourceError } = await import('../src/renderer/open-document')
    const api = served(await manyPages())
    const opened = await openPdfFile(api, '/doc.pdf')
    try {
      api.stamp.mtimeMs = 2
      const drawn = opened.doc.getPage(PAGES).then((page) => page.getOperatorList())
      await expect(Promise.race([drawn, opened.replaced])).rejects.toBeInstanceOf(StaleSourceError)
    } finally {
      opened.close()
    }
  })
})
