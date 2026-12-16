// the converter's font lookup (font-metrics) reads Buffer and process.platform:
// a worker has neither until these run, so they come first
import '@genoffice/host/buffer-global'
import '@genoffice/host/process-global'
import pdfiumWasmUrl from '@embedpdf/pdfium/pdfium.wasm?url'
import { convertPdfToDocx, type PdfiumModule } from '@genoffice/pdf2docx'
import { ownBuffer, serveOneShot } from '@genoffice/host/one-shot-worker'
import type { PdfImportRequest, PdfImportResult } from './pdf-import'

/**
 * Worker entry: convert one PDF to .docx with PDFium (wasm) off the UI thread.
 * The caller starts a fresh worker per file and terminates it afterwards, so
 * whatever a hostile PDF leaves in the wasm heap goes with the worker.
 */

async function loadPdfium(): Promise<PdfiumModule> {
  // the wasm is a bundled asset served next to this script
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

serveOneShot<PdfImportRequest, PdfImportResult>(async ({ bytes, maxPages }, progress) => {
  const pdfium = await loadPdfium()
  const result = await convertPdfToDocx(new Uint8Array(bytes), {
    pdfium,
    maxPages,
    onProgress: progress,
  })
  const docx = ownBuffer(result.docx)
  return { value: { docx, pages: result.pages }, transfer: [docx] }
})
