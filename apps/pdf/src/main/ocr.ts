import type { PdfOcrLine } from '../shared/ipc'

/**
 * Recognizing text in a scanned page. The desktop app ran the platform's own
 * engine (macOS Vision, Windows.Media.Ocr) through helper binaries; a page has
 * neither, so there is no engine and the viewer keeps scanned pages as images.
 */
export function ocrPagePng(_pngBase64: string): PdfOcrLine[] | null {
  return null
}
