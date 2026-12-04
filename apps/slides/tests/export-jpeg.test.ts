import { afterEach, describe, expect, it, vi } from 'vitest'

import { fetchExportJpegs, isPassthroughJpeg } from '../src/renderer/export-jpeg'

// Konva needs node-canvas; the page under test has no node that rasterizes
vi.mock('../src/renderer/export-render', () => ({
  rasterizeSlideNode: vi.fn(async () => null),
  renderSlidesToPngBase64: vi.fn(async () => []),
}))

/** SOI, an APP0 segment, then a frame header with `components` components. */
function jpeg(sof: number, components: number): Uint8Array<ArrayBuffer> {
  const app0 = [0xff, 0xe0, 0x00, 0x06, 0x4a, 0x46, 0x49, 0x46]
  const frame = [0xff, sof, 0x00, 8 + 3 * components, 0x08, 0x00, 0x10, 0x00, 0x10, components]
  for (let c = 0; c < components; c++) frame.push(c + 1, 0x11, 0x00)
  return new Uint8Array([0xff, 0xd8, ...app0, ...frame, 0xff, 0xd9])
}

describe('isPassthroughJpeg', () => {
  it('accepts baseline, extended and progressive grey or RGB frames', () => {
    expect(isPassthroughJpeg(jpeg(0xc0, 3))).toBe(true)
    expect(isPassthroughJpeg(jpeg(0xc1, 3))).toBe(true)
    expect(isPassthroughJpeg(jpeg(0xc2, 1))).toBe(true)
  })

  it('rejects CMYK, lossless and arithmetic-coded frames', () => {
    expect(isPassthroughJpeg(jpeg(0xc0, 4))).toBe(false)
    expect(isPassthroughJpeg(jpeg(0xc3, 3))).toBe(false)
    expect(isPassthroughJpeg(jpeg(0xc9, 3))).toBe(false)
  })

  it('rejects non-JPEG and truncated input', () => {
    expect(isPassthroughJpeg(new Uint8Array([0x89, 0x50, 0x4e, 0x47]))).toBe(false)
    expect(isPassthroughJpeg(jpeg(0xc0, 3).subarray(0, 14))).toBe(false)
    expect(isPassthroughJpeg(new Uint8Array([0xff, 0xd8, 0xff, 0xda, 0x00, 0x02]))).toBe(false)
  })
})

describe('fetchExportJpegs', () => {
  afterEach(() => vi.unstubAllGlobals())

  const media = (id: string, mime: string) =>
    `genoffice-slide-media://archive/${id}?mime=${encodeURIComponent(mime)}`

  it('returns the original bytes of slide-media JPEGs only', async () => {
    const rgb = jpeg(0xc0, 3)
    const bodies: Record<string, Uint8Array<ArrayBuffer>> = {
      [media('a', 'image/jpeg')]: rgb,
      [media('b', 'image/jpeg')]: jpeg(0xc0, 4),
    }
    const fetchMock = vi.fn(async (url: string) => {
      const body = bodies[url]
      return body ? new Response(body) : new Response(null, { status: 404 })
    })
    vi.stubGlobal('fetch', fetchMock)

    const out = await fetchExportJpegs([
      media('a', 'image/jpeg'),
      media('a', 'image/jpeg'),
      media('b', 'image/jpeg'),
      media('c', 'image/jpeg'),
      media('d', 'image/png'),
      'data:image/jpeg;base64,AAAA',
    ])

    expect(fetchMock.mock.calls.map(([url]) => url).sort()).toEqual([
      media('a', 'image/jpeg'),
      media('b', 'image/jpeg'),
      media('c', 'image/jpeg'),
    ])
    expect([...out.keys()]).toEqual([media('a', 'image/jpeg')])
    expect(out.get(media('a', 'image/jpeg'))).toBe(
      `data:image/jpeg;base64,${btoa(String.fromCharCode(...rgb))}`,
    )
  })

  it('leaves a picture whose fetch fails on the canvas route', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => {
        throw new Error('timed out')
      }),
    )
    expect((await fetchExportJpegs([media('a', 'image/jpeg')])).size).toBe(0)
  })
})

describe('renderSlidesToPdfPages', () => {
  afterEach(() => vi.unstubAllGlobals())

  it('writes a slide-media JPEG into the page with its original bytes', async () => {
    const { renderSlidesToPdfPages } = await import('../src/renderer/export-pages')
    const url = 'genoffice-slide-media://archive/photo?mime=image%2Fjpeg'
    const bytes = jpeg(0xc0, 3)
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => new Response(bytes)),
    )
    const img = document.createElement('img')
    img.src = url
    Object.defineProperty(img, 'naturalWidth', { value: 16 })
    Object.defineProperty(img, 'naturalHeight', { value: 16 })
    const { pages } = await renderSlidesToPdfPages(
      [
        {
          widthPx: 960,
          heightPx: 540,
          scale: 1,
          background: { kind: 'solid', color: '#FFFFFF' },
          nodes: [
            {
              id: 'p1',
              type: 'picture',
              sourceId: 's1',
              dataUrl: url,
              box: {
                x: 0,
                y: 0,
                w: 160,
                h: 160,
                rotationDeg: 0,
                flipH: false,
                flipV: false,
                centerX: 80,
                centerY: 80,
              },
            },
          ],
        },
      ],
      new Map([[url, img]]),
    )
    const page = pages[0]
    expect(page && 'svg' in page ? page.svg : '').toContain(
      `href="data:image/jpeg;base64,${btoa(String.fromCharCode(...bytes))}"`,
    )
  })
})
