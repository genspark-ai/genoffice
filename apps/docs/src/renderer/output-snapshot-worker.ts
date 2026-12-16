import { encodeDocument } from './encode-document'
import { rasterizeOutputStroke, type InkStroke, type InkRaster } from './editor/ink'

type Input = {
  parsed: Parameters<typeof encodeDocument>[0]
  document: Parameters<typeof encodeDocument>[1]
  settings: Parameters<typeof encodeDocument>[2]
}

self.onmessage = async ({ data }: MessageEvent<Input>) => {
  try {
    const strokes = new Map<InkStroke, InkRaster>()
    for (const annotation of data.settings.annotations ?? []) {
      if (annotation.stroke)
        strokes.set(annotation.stroke, await rasterizeOutputStroke(annotation.stroke))
    }
    const bytes = await encodeDocument(
      data.parsed,
      data.document,
      data.settings,
      undefined,
      (stroke) => {
        const raster = strokes.get(stroke)
        if (!raster) throw new Error('Ink image missing from output snapshot')
        return raster
      },
    )
    self.postMessage({ bytes }, { transfer: [bytes.buffer as ArrayBuffer] })
  } catch (error) {
    self.postMessage({ error: error instanceof Error ? error.message : String(error) })
  }
}
