/**
 * The picture a Slides object shows when it is displayed as its content: the
 * embedded file goes through its own editor's hidden PDF export and the first
 * page is drawn. A slide is kept whole; a document page or a sheet is cut down
 * to what is on it, as the object's own app hands PowerPoint only the content.
 */
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  headlessModuleFor,
  setHiddenExportPath,
  type HeadlessExportModule,
} from '@genoffice/electron-utils'

export interface ObjectPreview {
  png: Uint8Array
  /** size of the picture in points, before any scaling */
  widthPt: number
  heightPt: number
}

export interface PageBitmap {
  /** BGRA, row by row */
  pixels: Uint8Array
  width: number
  height: number
}

export interface ObjectPreviewDeps {
  /** the file's editor writes `input` out as a PDF at `outPath` */
  exportPdf: (module: HeadlessExportModule, input: string, outPath: string) => Promise<void>
  /** the PDF's first page, drawn at `scale` pixels per point on white */
  firstPage: (pdf: Uint8Array, scale: number) => Promise<PageBitmap | null>
  /** the part `rect` of the bitmap as a PNG */
  toPng: (page: PageBitmap, rect: PixelRect) => Uint8Array
}

export interface PixelRect {
  x: number
  y: number
  width: number
  height: number
}

const SCALE = 2
const PAD_PX = 4 * SCALE
/** what an object with nothing on its page yet is given, in points */
const EMPTY_PT = { width: 288, height: 144 }

/** The smallest box holding every pixel that is not white, or null on a blank page. */
export function inkBounds(page: PageBitmap): PixelRect | null {
  const { pixels, width, height } = page
  let [left, top, right, bottom] = [width, height, -1, -1]
  for (let y = 0; y < height; y++) {
    const row = y * width * 4
    for (let x = 0; x < width; x++) {
      const i = row + x * 4
      if (pixels[i]! > 250 && pixels[i + 1]! > 250 && pixels[i + 2]! > 250) continue
      if (x < left) left = x
      if (x > right) right = x
      if (y < top) top = y
      bottom = y
    }
  }
  if (right < 0) return null
  const x = Math.max(0, left - PAD_PX)
  const y = Math.max(0, top - PAD_PX)
  return {
    x,
    y,
    width: Math.min(width, right + 1 + PAD_PX) - x,
    height: Math.min(height, bottom + 1 + PAD_PX) - y,
  }
}

/** null when the kind has no renderer here or the file does not come through it. */
export async function renderObjectPreview(
  bytes: Uint8Array,
  ext: string,
  deps: ObjectPreviewDeps,
): Promise<ObjectPreview | null> {
  const module = headlessModuleFor(`object.${ext}`)
  if (module !== 'docs' && module !== 'sheets' && module !== 'slides') return null
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-object-preview-'))
  const input = join(dir, `object.${ext}`)
  const pdf = join(dir, 'object.pdf')
  try {
    setHiddenExportPath(input, true)
    setHiddenExportPath(pdf, true)
    await writeFile(input, bytes)
    await deps.exportPdf(module, input, pdf)
    const page = await deps.firstPage(new Uint8Array(await readFile(pdf)), SCALE)
    if (!page) return null
    const whole = { x: 0, y: 0, width: page.width, height: page.height }
    let rect: PixelRect = whole
    if (module !== 'slides') {
      const ink = inkBounds(page)
      rect = ink ?? {
        x: 0,
        y: 0,
        width: Math.min(page.width, EMPTY_PT.width * SCALE),
        height: Math.min(page.height, EMPTY_PT.height * SCALE),
      }
    }
    return {
      png: deps.toPng(page, rect),
      widthPt: rect.width / SCALE,
      heightPt: rect.height / SCALE,
    }
  } catch {
    return null
  } finally {
    setHiddenExportPath(input, false)
    setHiddenExportPath(pdf, false)
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
}
