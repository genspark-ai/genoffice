import pdfiumWasmUrl from '@embedpdf/pdfium/pdfium.wasm?url'
import type { PdfiumModule } from '@genoffice/pdf2docx'

/** PDFium (wasm) for a conversion worker; the wasm is a bundled asset served next to the script */
export async function loadPdfium(): Promise<PdfiumModule> {
  const response = await fetch(pdfiumWasmUrl)
  if (!response.ok) throw new Error(`pdfium.wasm: HTTP ${response.status}`)
  const wasmBinary = await response.arrayBuffer()
  const { init } = (await import('@embedpdf/pdfium')) as unknown as {
    init(overrides: object): Promise<object>
  }
  // a fixed program name: the wasm copies it into its heap as ASCII
  const wrapped = (await init({ wasmBinary, thisProgram: 'genoffice-docs' })) as {
    pdfium?: unknown
  }
  const m = (wrapped.pdfium ?? wrapped) as PdfiumModule & { _PDFiumExt_Init(): void }
  m._PDFiumExt_Init()
  return m
}
