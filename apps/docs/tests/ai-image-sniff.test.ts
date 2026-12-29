import { afterEach, describe, expect, it } from 'vitest'
import { embeddablePicture, sniffImageMime } from '../src/renderer/ai/tools'

// the shared ai:fetch-image handler labels every non-png/gif content-type as
// jpeg — the sniff must catch mislabeled webp/svg before they enter the docx
describe('sniffImageMime', () => {
  const b64 = (bytes: string) => Buffer.from(bytes, 'binary').toString('base64')

  it('identifies png, gif and jpeg by magic bytes', () => {
    expect(sniffImageMime(b64('\x89PNG\r\n\x1a\n....'))).toBe('image/png')
    expect(sniffImageMime(b64('GIF89a......'))).toBe('image/gif')
    expect(sniffImageMime(b64('\xff\xd8\xff\xe0....JFIF'))).toBe('image/jpeg')
  })

  it('identifies webp, bmp and tiff by magic bytes', () => {
    expect(sniffImageMime(b64('RIFF\0\0\0\0WEBPVP8 '))).toBe('image/webp')
    expect(sniffImageMime(b64('BM..............'))).toBe('image/bmp')
    expect(sniffImageMime(b64('II*\0............'))).toBe('image/tiff')
    expect(sniffImageMime(b64('MM\0*............'))).toBe('image/tiff')
  })

  it('rejects svg and other formats regardless of the reported content-type', () => {
    expect(sniffImageMime(b64('<svg xmlns="ht'))).toBeNull()
    expect(sniffImageMime(b64('RIFF\0\0\0\0WAVEfmt '))).toBeNull()
    expect(sniffImageMime('%%%not-base64%%%')).toBeNull()
  })
})

describe('embeddablePicture', () => {
  const PNG =
    'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEElEQVR42mNkYGD4z8DAwAAABQABAfmB5wAAAABJRU5ErkJggg=='
  const env = globalThis as unknown as Record<string, unknown>
  const kept = { bitmap: env.createImageBitmap, canvas: env.OffscreenCanvas }
  const drawn: string[] = []

  afterEach(() => {
    env.createImageBitmap = kept.bitmap
    env.OffscreenCanvas = kept.canvas
    drawn.length = 0
  })

  it('keeps png, jpeg and gif as they are', async () => {
    const png = Buffer.from('\x89PNG\r\n\x1a\n....', 'binary').toString('base64')
    expect(await embeddablePicture(png)).toEqual({ base64: png, mime: 'image/png' })
    expect(drawn).toEqual([])
  })

  it('redraws a generated webp as png, as manual insertion does', async () => {
    env.createImageBitmap = async (blob: Blob) => {
      drawn.push(blob.type)
      return { width: 2, height: 1, close: () => {} }
    }
    env.OffscreenCanvas = class {
      getContext = () => ({ drawImage: () => {} })
      convertToBlob = async () =>
        new Blob([Uint8Array.from(atob(PNG), (ch) => ch.charCodeAt(0)) as BlobPart], {
          type: 'image/png',
        })
    }
    const webp = Buffer.from('RIFF\0\0\0\0WEBPVP8 ', 'binary').toString('base64')
    expect(await embeddablePicture(webp)).toEqual({ base64: PNG, mime: 'image/png' })
    expect(drawn).toEqual(['image/webp'])
  })

  it('gives nothing for svg', async () => {
    const svg = Buffer.from('<svg xmlns="ht', 'binary').toString('base64')
    expect(await embeddablePicture(svg)).toBeNull()
  })
})
