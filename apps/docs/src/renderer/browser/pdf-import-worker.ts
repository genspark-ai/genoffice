// the converter's font lookup (font-metrics) reads Buffer and process.platform:
// a worker has neither until these run, so they come first
import '@genoffice/host/buffer-global'
import '@genoffice/host/process-global'
import {
  convertPdfToDocx,
  convertPdfToDocxParallel,
  localRangeWorker,
  openPdfDocument,
  PdfRangeSession,
  type PdfiumModule,
  type RangeWorker,
} from '@genoffice/pdf2docx'
import { ownBuffer, serveOneShot } from '@genoffice/host/one-shot-worker'
import type { PdfImportRequest, PdfImportResult } from './pdf-import'
import { loadPdfium } from './pdfium-loader'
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

/** a share of fewer pages than this is not worth a worker's start-up */
const PAGES_PER_WORKER = 40
/** most PDFium instances one conversion runs, this worker's included */
const MAX_RANGE_WORKERS = 4
/** each range worker holds its own copy of the PDF: their copies stay under this */
const RANGE_COPIES_MAX_BYTES = 400 * 1024 * 1024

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
  const cores = Math.max(1, (navigator.hardwareConcurrency || 2) - 1)
  const byMemory = 1 + Math.floor(RANGE_COPIES_MAX_BYTES / Math.max(1, pdf.byteLength))
  return Math.max(
    1,
    Math.min(MAX_RANGE_WORKERS, cores, Math.floor(pages / PAGES_PER_WORKER), byMemory),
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
      const copy = pdf.slice().buffer as ArrayBuffer
      workers.push(remoteRangeWorker(worker, { pdf: copy, options, index, count }))
    }
  } catch (error) {
    for (const w of workers) w.close()
    throw error
  }
  return workers
}

serveOneShot<PdfImportRequest, PdfImportResult>(async ({ bytes, maxPages }, progress) => {
  const pdfium = await loadPdfium()
  const pdf = new Uint8Array(bytes)
  const count = rangeWorkerCount(pdfium, pdf)
  const result =
    count > 1
      ? await convertPdfToDocxParallel(rangeWorkers(pdfium, pdf, maxPages, count), {
          onProgress: progress,
        })
      : await convertPdfToDocx(pdf, { pdfium, maxPages, onProgress: progress })
  const docx = ownBuffer(result.docx)
  return { value: { docx, pages: result.pages }, transfer: [docx] }
})
