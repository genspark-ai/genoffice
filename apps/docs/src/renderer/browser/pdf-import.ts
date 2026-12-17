import type { PdfLoadErrorCode } from '@genoffice/pdf2docx'
import {
  OneShotWorkerError,
  runInOneShotWorker,
  type OneShotProgress,
  transferableCopy,
  type OneShotWorkerFactory,
} from '@genoffice/host/one-shot-worker'

/**
 * PDF import for File ▸ Open: the PDF is converted to a new .docx in the
 * browser (@genoffice/pdf2docx on PDFium wasm) and opened as an unsaved
 * document. PDFs are untrusted input, so the conversion runs in its own
 * module worker that is terminated after every file (or when it overruns
 * its time budget), and oversized files are refused before any parsing.
 */

/** largest PDF the import converts */
export const PDF_IMPORT_MAX_BYTES = 200 * 1024 * 1024
/** most pages the import converts (every page is held in memory until the whole file is analyzed) */
export const PDF_IMPORT_MAX_PAGES = 1000
/** a conversion still running after this long is stopped */
export const PDF_IMPORT_TIMEOUT_MS = 10 * 60 * 1000

/** what a PDF converts to: a Word document (the import), a deck or a workbook */
export type PdfConvertTarget = 'docx' | 'pptx' | 'xlsx'

export interface PdfImportRequest {
  bytes: ArrayBuffer
  maxPages: number
  /** absent: docx */
  format?: PdfConvertTarget
}

/** what the worker gives back for a PDF it converted */
export interface PdfImportResult {
  /** the converted file, in the requested format */
  file: ArrayBuffer
  pages: number
}

export type PdfImportErrorCode = PdfLoadErrorCode | 'too-large' | 'failed'

export class PdfImportError extends Error {
  readonly code: PdfImportErrorCode

  constructor(code: PdfImportErrorCode, message: string) {
    super(message)
    this.name = 'PdfImportError'
    this.code = code
  }
}

/** a worker running the conversion; replaced in tests */
export type PdfImportWorkerFactory = OneShotWorkerFactory

const defaultWorker: PdfImportWorkerFactory = () =>
  new Worker(new URL('./pdf-import-worker.ts', import.meta.url), { type: 'module' })

/** convert PDF bytes to .docx bytes; failures throw PdfImportError */
export function convertPdfToDocxInWorker(
  bytes: Uint8Array,
  createWorker: PdfImportWorkerFactory = defaultWorker,
  timeoutMs = PDF_IMPORT_TIMEOUT_MS,
  /** how far the conversion has got (see ConvertOptions.onProgress) */
  onProgress?: (progress: OneShotProgress) => void,
): Promise<Uint8Array> {
  return convertPdfInWorker(bytes, 'docx', createWorker, timeoutMs, onProgress)
}

/** convert PDF bytes to a .docx, .pptx or .xlsx; failures throw PdfImportError */
export async function convertPdfInWorker(
  bytes: Uint8Array,
  format: PdfConvertTarget,
  createWorker: PdfImportWorkerFactory = defaultWorker,
  timeoutMs = PDF_IMPORT_TIMEOUT_MS,
  onProgress?: (progress: OneShotProgress) => void,
): Promise<Uint8Array> {
  if (bytes.byteLength > PDF_IMPORT_MAX_BYTES) {
    throw new PdfImportError('too-large', `PDF is ${bytes.byteLength} bytes`)
  }
  if (typeof Worker === 'undefined' && createWorker === defaultWorker) {
    throw new PdfImportError('failed', 'Web Workers are not available')
  }
  // a copy goes to the worker: the caller's bytes stay usable
  const copy = transferableCopy(bytes)
  try {
    const result = await runInOneShotWorker<PdfImportResult>({
      createWorker,
      request: { bytes: copy, maxPages: PDF_IMPORT_MAX_PAGES, format } satisfies PdfImportRequest,
      transfer: [copy],
      timeoutMs,
      what: 'PDF conversion',
      onProgress,
    })
    return new Uint8Array(result.file)
  } catch (error) {
    if (!(error instanceof OneShotWorkerError)) throw error
    // the converter's own refusals (password, too many pages, not a PDF) keep their code
    const code =
      error.failure === 'failed' && error.errorName === 'PdfLoadError' && error.code
        ? (error.code as PdfLoadErrorCode)
        : 'failed'
    throw new PdfImportError(code, error.message)
  }
}
