import pdfiumWasmUrl from '@embedpdf/pdfium/pdfium.wasm?url'
import hbSubsetWasmUrl from 'harfbuzzjs/hb-subset.wasm?url'

/**
 * The wasm the back end runs (PDFium for text and image edits, HarfBuzz for
 * font subsetting): bundled assets the page fetches from its own origin when
 * a feature first needs them.
 */
async function wasmBytes(url: string): Promise<ArrayBuffer> {
  // under Vitest the asset URL is a path on disk, served by no one
  const nodeFs = (
    globalThis as {
      process?: { getBuiltinModule?(id: string): unknown; versions?: { node?: string } }
    }
  ).process?.getBuiltinModule?.('node:fs') as
    { readFileSync(path: string): Uint8Array; existsSync(path: string): boolean } | undefined
  if (import.meta.env.MODE === 'test' && nodeFs) {
    const path = url.replace(/^\/@fs/, '')
    if (nodeFs.existsSync(path)) {
      const bytes = nodeFs.readFileSync(path)
      return bytes.buffer.slice(
        bytes.byteOffset,
        bytes.byteOffset + bytes.byteLength,
      ) as ArrayBuffer
    }
  }
  const response = await fetch(url)
  if (!response.ok) throw new Error(`${url}: HTTP ${response.status}`)
  return response.arrayBuffer()
}

export const pdfiumWasmBytes = (): Promise<ArrayBuffer> => wasmBytes(pdfiumWasmUrl)
export const hbSubsetWasmBytes = (): Promise<ArrayBuffer> => wasmBytes(hbSubsetWasmUrl)
