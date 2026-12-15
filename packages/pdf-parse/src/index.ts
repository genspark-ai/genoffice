/**
 * @onedesk/pdf-parse — the proofread chain's extraction layer: PDF text →
 * reading-ordered paragraph blocks whose character ranges map back to PDF-user-
 * space quads, so a detect suggestion can land as an annotation on the page.
 *
 * Two backends behind one interface:
 *
 * - `local` (default, zero dependencies): the caller hands in the page text
 *   layers it already has (the pdf app's pdfjs search index, OCR overlays
 *   included) and this package clusters them into paragraphs and builds the
 *   char↔quad mapping. No pdfium, no network, no Electron.
 * - `mineru` (interface slot, implementation lands with the self-hosted
 *   MinerU API): whole-file structured extraction — layout, tables, reading
 *   order — adapted into the same shapes. Until then it reports itself not
 *   ready instead of failing silently, and callers fall back to `local`.
 *
 * The parsed doc is an internal intermediate: nothing here is rendered as-is;
 * the UI sees proofread suggestions and annotations built on top of it.
 */

export type PdfParseBackendId = 'local' | 'mineru'

/** one extracted text run with its extent in PDF user space (y-up) */
export interface PdfTextSpanItem {
  /** character range in the page's concatenated text */
  start: number
  end: number
  /** x extent */
  x0: number
  x1: number
  /** y extent, y-up: bottom/top of the glyph run */
  yTop: number
  yBottom: number
  /** glyph-run height in points — drives the line/paragraph heuristics */
  size: number
}

/** one page's text layer, as the caller's extractor produced it */
export interface PdfPageTextInput {
  /** 1-based page number */
  page: number
  widthPt?: number
  heightPt?: number
  text: string
  items: PdfTextSpanItem[]
}

export type PdfParsedBlockKind = 'paragraph' | 'heading'

/** one reading-ordered block; `quads` are the block's per-line quads in the
 *  same shape as a MarkupInput's (8-number groups, y-up), so a suggestion
 *  span clipped out of it can be annotated without another coordinate pass */
export interface PdfParsedBlock {
  kind: PdfParsedBlockKind
  text: string
  /** [start, end) of `text` inside the page's concatenated text */
  range: [number, number]
  quads: number[][]
}

export interface PdfParsedPage {
  page: number
  widthPt: number
  heightPt: number
  /** false when the text layer is effectively empty (scanned page): the pass
   *  skips it instead of sending nothing to detect */
  hasTextLayer: boolean
  text: string
  blocks: PdfParsedBlock[]
}

export interface PdfParsedDoc {
  pages: PdfParsedPage[]
}

export type PdfParseErrorCode =
  'local-needs-pages' | 'mineru-not-configured' | 'mineru-not-implemented'

export class PdfParseError extends Error {
  constructor(
    public readonly code: PdfParseErrorCode,
    message: string,
  ) {
    super(message)
    this.name = 'PdfParseError'
  }
}

export interface PdfParseRequest {
  /** default 'local' */
  backend?: PdfParseBackendId
  /** local backend input: the caller's extracted text layers */
  pages?: PdfPageTextInput[]
  /** remote backend input: the raw file */
  bytes?: Uint8Array
  /** remote backend config (self-hosted MinerU service) */
  mineru?: { baseUrl: string; token: string }
  signal?: AbortSignal
  onProgress?: (page: number, total: number) => void
}

export interface PdfParseBackend {
  id: PdfParseBackendId
  parse(req: PdfParseRequest): Promise<PdfParsedDoc>
}

import { localBackend, mineruBackend } from './backends'

export { parsePagesLocal, quadsForRange } from './local'
export { localBackend, mineruBackend }

/** Pick a backend by id; absent means 'local'. Unknown ids fall back too —
 *  parse availability beats a hard error in a settings file. */
export function resolvePdfParseBackend(id?: PdfParseBackendId | undefined): PdfParseBackend {
  return id === 'mineru' ? mineruBackend() : localBackend()
}

/** One parse through the configured backend. The local backend clusters the
 *  caller-provided pages; the mineru slot posts the file to the self-hosted
 *  service once implemented (callers fall back to `local` on its not-ready
 *  error, mirroring how the proofread service falls back to the chat model). */
export async function parsePdfDocument(req: PdfParseRequest): Promise<PdfParsedDoc> {
  const backend = resolvePdfParseBackend(req.backend)
  if (backend.id === 'mineru') {
    // not-ready is recoverable: retry once on the local backend when the
    // caller also provided pages
    try {
      return await backend.parse(req)
    } catch (e) {
      if (e instanceof PdfParseError && req.pages && req.pages.length > 0)
        return localBackend().parse(req)
      throw e
    }
  }
  return backend.parse(req)
}
