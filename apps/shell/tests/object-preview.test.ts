import { describe, expect, it } from 'vitest'
import { existsSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { isHiddenExportPath } from '@genoffice/electron-utils'
import {
  inkBounds,
  renderObjectPreview,
  type ObjectPreviewDeps,
  type PageBitmap,
  type PixelRect,
} from '../src/main/object-preview'

/** a white page with one dark box on it */
function page(width: number, height: number, ink?: PixelRect): PageBitmap {
  const pixels = new Uint8Array(width * height * 4).fill(255)
  if (ink) {
    for (let y = ink.y; y < ink.y + ink.height; y++) {
      for (let x = ink.x; x < ink.x + ink.width; x++)
        pixels.fill(0, (y * width + x) * 4, (y * width + x) * 4 + 3)
    }
  }
  return { pixels, width, height }
}

function deps(
  drawn: PageBitmap | null,
  seen: { input?: string; module?: string; rect?: PixelRect },
) {
  return {
    exportPdf: async (module, input, outPath) => {
      seen.module = module
      seen.input = input
      // while it is drawn, neither file counts as a document of the user
      expect(isHiddenExportPath(input) && isHiddenExportPath(outPath)).toBe(true)
      expect(new Uint8Array(await readFile(input))).toEqual(new Uint8Array([1, 2, 3]))
      const { writeFile } = await import('node:fs/promises')
      await writeFile(outPath, 'pdf')
    },
    firstPage: async () => drawn,
    toPng: (_page, rect) => {
      seen.rect = rect
      return new Uint8Array([9])
    },
  } satisfies ObjectPreviewDeps
}

const FILE = new Uint8Array([1, 2, 3])

describe('inkBounds', () => {
  it('is the box around what is not white, with a margin kept inside the page', () => {
    expect(inkBounds(page(200, 100, { x: 50, y: 20, width: 30, height: 10 }))).toEqual({
      x: 42,
      y: 12,
      width: 46,
      height: 26,
    })
    expect(inkBounds(page(40, 30, { x: 0, y: 0, width: 40, height: 30 }))).toEqual({
      x: 0,
      y: 0,
      width: 40,
      height: 30,
    })
    expect(inkBounds(page(40, 30))).toBeNull()
  })
})

describe('renderObjectPreview', () => {
  it('cuts a document page down to its content and reports the size in points', async () => {
    const seen: Parameters<typeof deps>[1] = {}
    const r = await renderObjectPreview(
      FILE,
      'docx',
      deps(page(1224, 1584, { x: 144, y: 144, width: 600, height: 200 }), seen),
    )
    expect(seen.module).toBe('docs')
    expect(seen.rect).toEqual({ x: 136, y: 136, width: 616, height: 216 })
    expect(r).toEqual({ png: new Uint8Array([9]), widthPt: 308, heightPt: 108 })
    // nothing of the copy is left behind
    expect(existsSync(seen.input!)).toBe(false)
    expect(isHiddenExportPath(seen.input!)).toBe(false)
  })

  it('keeps a slide whole, and gives a page with nothing on it a small blank picture', async () => {
    const seen: Parameters<typeof deps>[1] = {}
    const slide = await renderObjectPreview(FILE, 'pptx', deps(page(1920, 1080), seen))
    expect(seen.module).toBe('slides')
    expect(slide).toMatchObject({ widthPt: 960, heightPt: 540 })
    const sheet = await renderObjectPreview(FILE, 'xlsx', deps(page(1224, 1584), seen))
    expect(seen.module).toBe('sheets')
    expect(sheet).toMatchObject({ widthPt: 288, heightPt: 144 })
  })

  it('is null for a kind no editor here draws, a file that fails to export, and a PDF with no page', async () => {
    const seen: Parameters<typeof deps>[1] = {}
    expect(await renderObjectPreview(FILE, 'doc', deps(page(10, 10), seen))).toBeNull()
    expect(seen.module).toBeUndefined()
    expect(await renderObjectPreview(FILE, 'docx', deps(null, seen))).toBeNull()
    const failing = {
      ...deps(page(10, 10), seen),
      exportPdf: async () => {
        throw new Error('not a document')
      },
    }
    expect(await renderObjectPreview(FILE, 'docx', failing)).toBeNull()
  })
})
