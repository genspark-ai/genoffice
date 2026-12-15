/**
 * The two backends behind PdfParseBackend. The local one is done; the MinerU
 * one is the interface slot the self-hosted service (dual3090: MinerU 4.4.4 +
 * DocVortex 0.9, both with narrative) fills in phase two — until then it
 * reports itself not ready so parsePdfDocument can fall back to local, and
 * its configuration surface (baseUrl + token, the LangFixer channel's pattern)
 * already exists so nothing else has to change when the adapter lands.
 */
import {
  PdfParseError,
  type PdfParseBackend,
  type PdfParseRequest,
  type PdfParsedDoc,
} from './index'
import { parsePagesLocal } from './local'

export function localBackend(): PdfParseBackend {
  return {
    id: 'local',
    async parse(req: PdfParseRequest): Promise<PdfParsedDoc> {
      if (!req.pages || req.pages.length === 0)
        throw new PdfParseError(
          'local-needs-pages',
          'the local backend parses caller-extracted pages; no pages were provided',
        )
      req.onProgress?.(req.pages.length, req.pages.length)
      return parsePagesLocal(req.pages)
    },
  }
}

export function mineruBackend(): PdfParseBackend {
  return {
    id: 'mineru',
    async parse(req: PdfParseRequest): Promise<PdfParsedDoc> {
      const baseUrl = req.mineru?.baseUrl?.trim() ?? ''
      if (!baseUrl)
        throw new PdfParseError(
          'mineru-not-configured',
          'the MinerU backend needs a service baseUrl in settings',
        )
      if (!req.bytes)
        throw new PdfParseError(
          'mineru-not-configured',
          'the MinerU backend parses the file itself; no bytes were provided',
        )
      // phase two: POST the file to {baseUrl} (Bearer token from settings) and
      // adapt the structured response — layout blocks, tables, reading order,
      // bboxes — into the same PdfParsedDoc shape. Until then the slot answers
      // not-implemented and parsePdfDocument falls back to local when pages exist.
      throw new PdfParseError(
        'mineru-not-implemented',
        'the MinerU backend adapter lands in phase two',
      )
    },
  }
}
