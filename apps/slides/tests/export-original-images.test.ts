import { afterEach, describe, expect, it, vi } from 'vitest'

import {
  jpegComponents,
  originalImageHref,
  withOriginalJpegs,
} from '../src/renderer/export-original-images'

function jpeg(sof: number, components: number): Uint8Array {
  const app0 = [0xff, 0xe0, 0x00, 0x04, 0x00, 0x00]
  const frame = [0xff, sof, 0x00, 0x0b, 0x08, 0x00, 0x10, 0x00, 0x10, components, 0x01, 0x11, 0x00]
  return new Uint8Array([0xff, 0xd8, ...app0, ...frame, 0xff, 0xd9])
}

const img = (src: string) => ({ src, currentSrc: '' }) as HTMLImageElement
const media = (id: string, mime: string) =>
  `genoffice-slide-media://archive/${id}?mime=${encodeURIComponent(mime)}`

afterEach(() => vi.unstubAllGlobals())

describe('jpegComponents', () => {
  it('reads the component count of baseline and progressive frames only', () => {
    expect(jpegComponents(jpeg(0xc0, 3))).toBe(3)
    expect(jpegComponents(jpeg(0xc2, 1))).toBe(1)
    expect(jpegComponents(jpeg(0xc0, 4))).toBe(4)
    expect(jpegComponents(jpeg(0xc3, 3))).toBe(0)
    expect(jpegComponents(jpeg(0xc9, 3))).toBe(0)
    expect(jpegComponents(new Uint8Array([0x89, 0x50, 0x4e, 0x47]))).toBe(0)
  })
})

describe('withOriginalJpegs', () => {
  it('offers the bytes of grey and RGB JPEG media during the export and drops them after', async () => {
    const bodies: Record<string, Uint8Array> = {
      [media('rgb', 'image/jpeg')]: jpeg(0xc0, 3),
      [media('cmyk', 'image/jpeg')]: jpeg(0xc0, 4),
      [media('png', 'image/png')]: jpeg(0xc0, 3),
    }
    const fetched: string[] = []
    vi.stubGlobal('fetch', async (url: string) => {
      fetched.push(url)
      return { ok: true, arrayBuffer: async () => bodies[url].buffer }
    })
    const urls = Object.keys(bodies)
    const during = await withOriginalJpegs(
      [...urls, 'data:image/jpeg;base64,AAAA'].map(img),
      async () => urls.map(originalImageHref),
    )
    expect(fetched.sort()).toEqual([urls[1], urls[0]].sort())
    expect(during[0]).toMatch(/^data:image\/jpeg;base64,\/9j/)
    expect(during[1]).toBeUndefined()
    expect(during[2]).toBeUndefined()
    expect(originalImageHref(urls[0])).toBeUndefined()
  })

  it('leaves a picture on the canvas route when its bytes cannot be fetched', async () => {
    vi.stubGlobal('fetch', async () => {
      throw new Error('gone')
    })
    const url = media('lost', 'image/jpeg')
    expect(await withOriginalJpegs([img(url)], async () => originalImageHref(url))).toBeUndefined()
  })
})
