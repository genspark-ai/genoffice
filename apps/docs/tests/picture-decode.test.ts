/** Pictures the file does not hold as they are (BMP, WebP, TIFF) are taken as the PNG they are drawn again as. */
import { afterEach, describe, expect, it } from 'vitest'
import { clipboardHasPicture, readClipboardPicture } from '../src/renderer/editor/paste-actions'
import { storablePicture } from '../src/renderer/editor/picture-decode'

const storablePictureUrl = async (url: string) => (await storablePicture(url))?.dataUrl ?? null

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEElEQVR42mNkYGD4z8DAwAAABQABAfmB5wAAAABJRU5ErkJggg=='
const bytes = (base64: string) => Uint8Array.from(atob(base64), (ch) => ch.charCodeAt(0))

const env = globalThis as unknown as Record<string, unknown>
const kept = { bitmap: env.createImageBitmap, canvas: env.OffscreenCanvas }
const drawn: string[] = []

/** jsdom draws nothing: a canvas that reads what is not marked broken and gives the PNG above */
function standInCanvas() {
  env.createImageBitmap = async (blob: Blob) => {
    if ((await blob.text()).startsWith('broken')) throw new Error('cannot decode')
    drawn.push(blob.type)
    return { width: 2, height: 1, close: () => {} }
  }
  env.OffscreenCanvas = class {
    getContext = () => ({ drawImage: () => {} })
    convertToBlob = async () => new Blob([bytes(PNG) as BlobPart], { type: 'image/png' })
  }
}

afterEach(() => {
  env.createImageBitmap = kept.bitmap
  env.OffscreenCanvas = kept.canvas
  drawn.length = 0
  Object.defineProperty(navigator, 'clipboard', { value: undefined, configurable: true })
})

describe('a picture in a form the file can hold', () => {
  it('PNG, JPEG and GIF stay as they are', async () => {
    for (const mime of ['image/png', 'image/jpeg', 'image/gif']) {
      const url = `data:${mime};base64,AAAA`
      expect(await storablePictureUrl(url)).toBe(url)
    }
  })

  it('BMP and WebP are drawn again as PNG', async () => {
    standInCanvas()
    expect(await storablePictureUrl(`data:image/bmp;base64,${btoa('BM..')}`)).toBe(
      `data:image/png;base64,${PNG}`,
    )
    expect(await storablePictureUrl(`data:image/webp;base64,${btoa('RIFF')}`)).toBe(
      `data:image/png;base64,${PNG}`,
    )
    expect(drawn).toEqual(['image/bmp', 'image/webp'])
  })

  it('what cannot be read, and any other format, gives nothing', async () => {
    standInCanvas()
    expect(await storablePictureUrl(`data:image/bmp;base64,${btoa('broken')}`)).toBeNull()
    expect(await storablePictureUrl('data:image/bmp;base64,***')).toBeNull()
    expect(await storablePictureUrl(`data:image/tiff;base64,${btoa('not a tiff')}`)).toBeNull()
    expect(await storablePictureUrl(`data:image/heic;base64,${btoa('ftyp')}`)).toBeNull()
  })
})

describe('Change Picture from the clipboard', () => {
  const offer = (type: string, body: string | Uint8Array) =>
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: {
        read: async () => [
          {
            types: ['text/plain', type],
            getType: async () => new Blob([body as BlobPart], { type }),
          },
        ],
      },
    })

  it('takes a BMP on the clipboard as the PNG it is drawn again as', async () => {
    standInCanvas()
    offer('image/bmp', 'BM..')
    expect(await clipboardHasPicture()).toBe(true)
    expect(await readClipboardPicture()).toEqual({ dataUrl: `data:image/png;base64,${PNG}` })
  })

  it('takes a PNG as it is, and nothing from a picture that cannot be read', async () => {
    standInCanvas()
    offer('image/png', bytes(PNG))
    expect(await readClipboardPicture()).toEqual({ dataUrl: `data:image/png;base64,${PNG}` })
    expect(drawn).toEqual([])
    offer('image/webp', 'broken')
    expect(await readClipboardPicture()).toBeNull()
    offer('image/heic', 'ftyp')
    expect(await clipboardHasPicture()).toBe(false)
  })
})
