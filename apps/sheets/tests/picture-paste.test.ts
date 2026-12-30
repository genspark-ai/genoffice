import { describe, expect, it } from 'vitest'

import {
  fitPictureFrame,
  htmlIsFromExcel,
  installEnginePicturePaste,
  installOpenCellPaste,
  pickTransferImage,
  pictureFileProblem,
  pointInRect,
  transferHasImage,
  transferIsTextWithBitmap,
  type EngineCellPaste,
  type TransferItemLike,
  type TransferLike,
} from '../src/renderer/picture-paste'

function imageItem(type = 'image/png', withFile = true): TransferItemLike {
  const file = withFile ? ({ name: 'image.png', type, size: 10 } as unknown as File) : null
  return { kind: 'file', type, getAsFile: () => file }
}

function stringItem(type: string): TransferItemLike {
  return { kind: 'string', type, getAsFile: () => null }
}

function transfer(items: TransferItemLike[], data: Record<string, string> = {}): TransferLike {
  return { items, getData: (format) => data[format] ?? '' }
}

describe('pickTransferImage', () => {
  it('takes a bare screenshot', () => {
    const file = pickTransferImage(transfer([imageItem()]))
    expect(file?.type).toBe('image/png')
  })

  it('takes a browser "Copy image" (bitmap plus an <img> fragment)', () => {
    const data = transfer([stringItem('text/html'), imageItem()], {
      'text/html': '<meta charset="utf-8"><img src="https://example.test/a.png" alt="a">',
    })
    expect(pickTransferImage(data)).not.toBeNull()
  })

  it('leaves an Excel copy (its markup plus a rendered bitmap) to the cell paste', () => {
    const data = transfer([stringItem('text/plain'), stringItem('text/html'), imageItem()], {
      'text/plain': '1\t2\n3\t4',
      'text/html':
        '<table xmlns:x="urn:schemas-microsoft-com:office:excel"><tr><td class="xl1">1</td></tr></table>',
    })
    expect(pickTransferImage(data)).toBeNull()
  })

  it('claims a picture copied from an Office app, whose HTML carries the Office namespace', () => {
    const data = transfer([stringItem('text/html'), imageItem()], {
      'text/html':
        '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word"><body><img src="file:///clip_image001.png"></body></html>',
    })
    expect(pickTransferImage(data)).not.toBeNull()
  })

  it('leaves a table copied from an Office app to the cell paste', () => {
    const data = transfer([stringItem('text/html'), imageItem()], {
      'text/html':
        '<html xmlns:o="urn:schemas-microsoft-com:office:office"><body><table><tr><td>1</td></tr></table></body></html>',
    })
    expect(pickTransferImage(data)).toBeNull()
  })

  it('leaves text copied from an Office app (with its incidental bitmap) to the cell paste', () => {
    const data = transfer([stringItem('text/plain'), stringItem('text/html'), imageItem()], {
      'text/plain': 'hello',
      'text/html':
        '<html xmlns:o="urn:schemas-microsoft-com:office:office"><body><p class="MsoNormal">hello</p></body></html>',
    })
    expect(pickTransferImage(data)).toBeNull()
  })

  // The engine pastes the file of every transfer that carries one, unless the
  // HTML comes from Excel. A picture left to the engine is a drawing in its
  // own model, which the save path never sees: it is visible, and it is gone
  // after the next save (genoffice#2566).
  it('claims the bitmap of a table copy that is not from Excel', () => {
    const data = transfer([stringItem('text/plain'), stringItem('text/html'), imageItem()], {
      'text/plain': '1\t2\n3\t4',
      'text/html': '<table><tr><td>1</td><td>2</td></tr></table>',
    })
    expect(pickTransferImage(data)).not.toBeNull()
  })

  it('claims the stray bitmap of a text copy, because the engine pastes the file', () => {
    const data = transfer([stringItem('text/plain'), imageItem('image/tiff')], {
      'text/plain': 'hello',
    })
    expect(pickTransferImage(data)).not.toBeNull()
  })

  it('ignores transfers without an image file', () => {
    expect(
      pickTransferImage(transfer([stringItem('text/plain')], { 'text/plain': 'x' })),
    ).toBeNull()
    expect(pickTransferImage(transfer([]))).toBeNull()
    expect(transferHasImage(transfer([stringItem('text/html')]))).toBe(false)
  })

  it('reads the Excel markers the engine reads', () => {
    expect(
      htmlIsFromExcel('<table xmlns:x="urn:schemas-microsoft-com:office:excel"></table>'),
    ).toBe(true)
    expect(htmlIsFromExcel('<td class="xl1">a</td>')).toBe(true)
    expect(htmlIsFromExcel('<html><body>hi</body></html>')).toBe(false)
    expect(htmlIsFromExcel('')).toBe(false)
  })

  it('reports an image during drag-over even before the file is readable', () => {
    expect(transferHasImage(transfer([imageItem('image/jpeg', false)]))).toBe(true)
    expect(pickTransferImage(transfer([imageItem('image/jpeg', false)]))).toBeNull()
  })
})

describe('pictureFileProblem', () => {
  it('accepts png/jpeg/gif within 20 MB and normalises image/jpg', () => {
    expect(pictureFileProblem({ size: 1024, type: 'image/png' })).toBeNull()
    expect(pictureFileProblem({ size: 1024, type: 'image/jpg' })).toBeNull()
    expect(pictureFileProblem({ size: 20 * 1024 * 1024, type: 'image/gif' })).toBeNull()
  })

  it('rejects oversize and unsupported files', () => {
    expect(pictureFileProblem({ size: 20 * 1024 * 1024 + 1, type: 'image/png' })).toBe('too-large')
    expect(pictureFileProblem({ size: 10, type: 'image/webp' })).toBe('bad-type')
    expect(pictureFileProblem({ size: 10, type: 'image/tiff' })).toBe('bad-type')
  })
})

describe('fitPictureFrame', () => {
  it('maps natural pixels onto the 80x22 cell grid', () => {
    expect(fitPictureFrame(400, 220)).toEqual({ columns: 5, rows: 10 })
  })

  it('scales wide images down to a 480px frame', () => {
    expect(fitPictureFrame(1920, 1080)).toEqual({ columns: 6, rows: 12 })
  })

  it('clamps tiny and tall images', () => {
    expect(fitPictureFrame(1, 1)).toEqual({ columns: 2, rows: 2 })
    expect(fitPictureFrame(100, 5000)).toEqual({ columns: 2, rows: 40 })
  })
})

describe('pointInRect', () => {
  const rect = { left: 10, top: 20, right: 110, bottom: 220 }

  it('accepts points inside and on the leading edges', () => {
    expect(pointInRect(10, 20, rect)).toBe(true)
    expect(pointInRect(50, 100, rect)).toBe(true)
  })

  it('rejects points outside and on the trailing edges', () => {
    expect(pointInRect(9, 100, rect)).toBe(false)
    expect(pointInRect(110, 100, rect)).toBe(false)
    expect(pointInRect(50, 220, rect)).toBe(false)
    expect(pointInRect(50, 19, rect)).toBe(false)
  })
})

describe('installEnginePicturePaste', () => {
  const file = (type: string): File => ({ name: 'a', type, size: 1 }) as unknown as File
  const engine = () => {
    const pasted: File[][] = []
    const service = {
      async _pasteFiles(files: File[]): Promise<boolean> {
        pasted.push(files)
        return true
      },
    }
    return { service, pasted }
  }

  it('inserts every pasted image as the app picture and keeps the engine out', async () => {
    const { service, pasted } = engine()
    const inserted: File[] = []
    installEnginePicturePaste(service, (image) => inserted.push(image))
    const png = file('image/png')
    const jpeg = file('image/jpeg')
    await expect(service._pasteFiles([png, file('text/plain'), jpeg])).resolves.toBe(true)
    expect(inserted).toEqual([png, jpeg])
    expect(pasted).toEqual([])
  })

  it('leaves a paste without images to the engine', async () => {
    const { service, pasted } = engine()
    const inserted: File[] = []
    installEnginePicturePaste(service, (image) => inserted.push(image))
    const text = file('text/plain')
    await service._pasteFiles([text])
    expect(inserted).toEqual([])
    expect(pasted).toEqual([[text]])
  })

  it('hands the paste back to the engine once disposed', async () => {
    const { service, pasted } = engine()
    const inserted: File[] = []
    installEnginePicturePaste(service, (image) => inserted.push(image))()
    await service._pasteFiles([file('image/png')])
    expect(inserted).toEqual([])
    expect(pasted).toHaveLength(1)
  })
})

describe('transferIsTextWithBitmap', () => {
  it('is text when the markup has no picture in it', () => {
    const data = transfer([stringItem('text/plain'), stringItem('text/html'), imageItem()], {
      'text/plain': 'quarterly totals',
      'text/html': '<p>quarterly totals</p>',
    })
    expect(transferIsTextWithBitmap(data)).toBe(true)
  })

  it('is a picture when a copied image file brings only its name', () => {
    const data = transfer([stringItem('text/plain'), imageItem()], { 'text/plain': 'photo.png' })
    expect(transferIsTextWithBitmap(data)).toBe(false)
  })

  it('is a picture when the markup is the image itself', () => {
    const data = transfer([stringItem('text/plain'), stringItem('text/html'), imageItem()], {
      'text/plain': 'https://example.test/a.png',
      'text/html': '<img src="https://example.test/a.png" alt="a">',
    })
    expect(transferIsTextWithBitmap(data)).toBe(false)
  })
})

describe('installOpenCellPaste', () => {
  const IMG = '<img src="data:image/png;base64,iVBORw0KGgo=">'
  // one clipboard, pasted by the button; what the engine and the app each got
  const press = async (parts: Record<string, string>) => {
    const engine: unknown[] = []
    const inserted: File[] = []
    const service = {
      async paste(_items: readonly ClipboardItem[]): Promise<boolean> {
        engine.push('as copied')
        return false
      },
      // like the engine: without any text nothing was pasted
      async legacyPaste(data: { html: string; text: string }): Promise<boolean> {
        engine.push(data)
        return data.html !== '' || data.text !== ''
      },
    }
    installOpenCellPaste(service, (file) => inserted.push(file))
    const item = {
      types: Object.keys(parts),
      getType: async (type: string) => new Blob([parts[type] ?? ''], { type }),
    }
    // anything but true sends the clipboard on to the cells of the grid
    await expect(service.paste([item as unknown as ClipboardItem])).resolves.toBe(true)
    return { engine, inserted }
  }
  const plain = (text: string) => ({ engine: [{ html: '', text, files: [] }], inserted: [] })

  it("inserts a copied picture, and a browser's Copy image, as the app picture", async () => {
    for (const html of [undefined, '<img src="https://example.test/a.png">']) {
      const { engine, inserted } = await press({
        'image/png': 'bytes',
        ...(html === undefined ? {} : { 'text/html': html }),
      })
      expect(engine).toEqual([])
      expect(inserted).toHaveLength(1)
      await expect(inserted[0]!.text()).resolves.toBe('bytes')
    }
  })

  it('pastes the plain text when a picture is only in the markup', async () => {
    const html = `<p>start ${IMG.repeat(60)} end</p>`
    expect(await press({ 'text/plain': 'start end', 'text/html': html })).toEqual(
      plain('start end'),
    )
    expect(await press({ 'text/html': html })).toEqual(plain(''))
  })

  it('pastes the plain text of a table, never the bitmap beside it', async () => {
    const table = (cell: string): string => `<table><tr><td>${cell}</td></tr></table>`
    const bitmap = { 'image/png': 'x' }
    const text = { 'text/plain': 'total' }
    expect(await press({ ...text, 'text/html': table('total') })).toEqual(plain('total'))
    expect(await press({ ...bitmap, ...text, 'text/html': table('total') })).toEqual(plain('total'))
    expect(await press({ ...bitmap, ...text, 'text/html': table(`total ${IMG}`) })).toEqual(
      plain('total'),
    )
    // a blank cell, and a table that comes without its text
    expect(await press({ 'text/html': table('') })).toEqual(plain(''))
    expect(await press({ ...bitmap, 'text/plain': '\r\n', 'text/html': table('&nbsp;') })).toEqual(
      plain('\r\n'),
    )
    expect(await press({ ...bitmap, 'text/html': table(`N1 ${IMG}`) })).toEqual(plain(''))
  })

  it('leaves every other text to the engine, formatting and all', async () => {
    const untouched = { engine: ['as copied'], inserted: [] }
    const text = { 'text/plain': 'total' }
    expect(await press(text)).toEqual(untouched)
    expect(await press({ ...text, 'text/html': '<b>total</b>' })).toEqual(untouched)
    expect(await press({ ...text, 'text/html': '<b>total</b>', 'image/png': 'x' })).toEqual(
      untouched,
    )
    expect(await press({ ...text, 'image/png': 'x' })).toEqual(untouched)
    expect(await press({ ...text, 'image/svg+xml': '<svg/>' })).toEqual(untouched)
  })

  it('still reports a paste that breaks', async () => {
    const broken = async (): Promise<boolean> => Promise.reject(new Error('broken'))
    const service = { paste: broken, legacyPaste: broken }
    installOpenCellPaste(service, () => undefined)
    await expect((service as EngineCellPaste).paste([])).rejects.toThrow('broken')
  })

  it('keeps pictures out of what the keyboard pastes, and hands both back', async () => {
    const got: object[] = []
    const legacyPaste = async (data: object): Promise<boolean> => got.push(data) > 0
    const service = { paste: async () => true, legacyPaste }
    const dispose = installOpenCellPaste(service, () => undefined)
    const bitmap = new File(['x'], 'a.png', { type: 'image/png' })
    await service.legacyPaste({ html: `<p>a ${IMG}</p>`, text: 'a', files: [bitmap] })
    await service.legacyPaste({ html: '<b>a</b>', text: 'a', files: [bitmap] })
    expect(got).toEqual([
      { html: '', text: 'a', files: [] },
      { html: '<b>a</b>', text: 'a', files: [] },
    ])
    dispose()
    expect(service.legacyPaste).toBe(legacyPaste)
  })
})
