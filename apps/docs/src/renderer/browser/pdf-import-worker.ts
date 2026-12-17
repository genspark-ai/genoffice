// the converter's font lookup (font-metrics) reads Buffer and process.platform:
// a worker has neither until these run, so they come first
import '@genoffice/host/buffer-global'
import '@genoffice/host/process-global'
import {
  convertPdfToDocx,
  convertPdfToDocxParallel,
  convertPdfToPptx,
  convertPdfToXlsx,
  localRangeWorker,
  openPdfDocument,
  PdfRangeSession,
  type PdfiumModule,
  type RangeWorker,
} from '@genoffice/pdf2docx'
import { ownBuffer, serveOneShot } from '@genoffice/host/one-shot-worker'
import type { PdfImportRequest, PdfImportResult } from './pdf-import'
import { loadPdfium } from './pdfium-loader'
import { rangeInstanceCount } from './pdf-range-budget'
import { remoteRangeWorker } from './pdf-range-protocol'

/**
 * Worker entry: convert one PDF to .docx with PDFium (wasm) off the UI thread.
 * The caller starts a fresh worker per file and terminates it afterwards, so
 * whatever a hostile PDF leaves in the wasm heap goes with the worker.
 *
 * A long PDF is split over range workers this worker starts (they end with
 * it): it converts the first share of the pages itself and coordinates the
 * rest (@genoffice/pdf2docx parallel.ts), for the same .docx.
 */

/** how many PDFium instances to convert this PDF with (1: this worker alone) */
function rangeWorkerCount(pdfium: PdfiumModule, pdf: Uint8Array): number {
  if (typeof Worker === 'undefined') return 1
  let pages: number
  try {
    const open = openPdfDocument(pdfium, pdf)
    try {
      pages = pdfium._FPDF_GetPageCount(open.doc)
    } finally {
      open.close()
    }
  } catch {
    // a PDF that will not open (password, damage) fails the same way on one worker
    return 1
  }
  const device = navigator as Navigator & { deviceMemory?: number }
  return rangeInstanceCount(
    pages,
    pdf.byteLength,
    navigator.hardwareConcurrency || 2,
    device.deviceMemory,
  )
}

function rangeWorkers(
  pdfium: PdfiumModule,
  pdf: Uint8Array,
  maxPages: number,
  count: number,
): RangeWorker[] {
  const options = { maxPages }
  const workers: RangeWorker[] = []
  try {
    workers.push(localRangeWorker(new PdfRangeSession(pdfium, pdf, options, 0, count)))
    for (let index = 1; index < count; index++) {
      const worker = new Worker(new URL('./pdf-range-worker.ts', import.meta.url), {
        type: 'module',
      })
      // the copy is made when the conversion starts this worker, and moves to it
      workers.push(
        remoteRangeWorker(worker, () => ({
          pdf: pdf.slice().buffer as ArrayBuffer,
          options,
          index,
          count,
        })),
      )
    }
  } catch (error) {
    for (const w of workers) w.close()
    throw error
  }
  return workers
}

serveOneShot<PdfImportRequest, PdfImportResult>(async ({ bytes, maxPages, format }, progress) => {
  const pdfium = await loadPdfium()
  const pdf = new Uint8Array(bytes)
  // a deck or a workbook (the PDF editor's Convert menu) on this worker alone
  if (format === 'pptx' || format === 'xlsx') {
    const options = { pdfium, maxPages, onProgress: progress }
    const out =
      format === 'pptx'
        ? (await convertPdfToPptx(pdf, options)).pptx
        : (await convertPdfToXlsx(pdf, options)).xlsx
    const file = ownBuffer(out)
    return { value: { file, pages: 0 }, transfer: [file] }
  }
  const count = rangeWorkerCount(pdfium, pdf)
  const result =
    count > 1
      ? await convertPdfToDocxParallel(rangeWorkers(pdfium, pdf, maxPages, count), {
          onProgress: progress,
        })
      : await convertPdfToDocx(pdf, { pdfium, maxPages, onProgress: progress })
  const file = ownBuffer(result.docx)
  return { value: { file, pages: result.pages }, transfer: [file] }
})
