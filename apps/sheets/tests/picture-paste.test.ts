import { describe, expect, it } from 'vitest'

import {
  fitPictureFrame,
  htmlIsFromExcel,
  installEnginePicturePaste,
  pickTransferImage,
  pictureFileProblem,
  pointInRect,
  transferHasImage,
  transferIsTextWithBitmap,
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
