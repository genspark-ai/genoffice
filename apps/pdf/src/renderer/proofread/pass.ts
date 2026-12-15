/**
 * AI proofread pass over a PDF (phase one: detect and collect only).
 *
 * The same paragraph walk as the Word path (apps/docs proofread.ts's
 * runProofreadDetectPass), but the walk target is @onedesk/pdf-parse's
 * paragraph blocks instead of ProseMirror textblocks, and a suggestion carries
 * the page it came from plus the PDF-user-space quads its span maps to —
 * phase two renders those as annotations. Nothing lands in the document
 * during the pass: rows wait for the user in the review list, like Word.
 *
 * The pure helpers (byte→UTF-16 span mapping, error filtering, language hint,
 * type buckets) come from @onedesk/proofread-core, shared with docs.
 */
import {
  detectEdits,
  errorTypeLabelKey,
  proofreadLangHint,
  type ProofreadDetectResult,
  type ProofreadErrorTypeKey,
  type ProofreadFeedbackEdit,
} from '@onedesk/proofread-core'
import { quadsForRange, type PdfParsedDoc, type PdfPageTextInput } from '@onedesk/pdf-parse'

/** one detect suggestion, addressed by page and by the quads it maps to */
export interface PdfProofreadSuggestion {
  /** row key, unique within one session */
  id: number
  /** 1-based page number for the row caption */
  page: number
  /** 0-based index into the parsed doc's pages (resume bookkeeping) */
  pageIndex: number
  /** the paragraph's text as the service saw it */
  paraText: string
  /** the reported span inside paraText */
  start: number
  end: number
  /** the span as the service quoted it; '' for a pure insertion */
  original: string
  /** the whole-sentence replacement the service proposes */
  correction: string
  /** the service's raw error object, echoed verbatim to /gec/feedback */
  error: unknown
  /** the language hint the service was called with */
  lang: string
  /** precomputed grammar/punctuation key for the row badge */
  typeKey: ProofreadErrorTypeKey
  /** the span's quads in PDF user space (y-up), MarkupInput shape */
  quads: number[][]
  /** the feedback record for /gec/feedback; from/to are page-text offsets */
  feedback: ProofreadFeedbackEdit
}

/** one walkable block of the parsed doc, in reading order */
export interface PdfProofreadBlockRef {
  /** 1-based page number */
  page: number
  /** 0-based index into the parsed doc's pages */
  pageIndex: number
  text: string
  /** [start, end) of the block's text inside the page's text */
  range: [number, number]
}

/** every non-empty paragraph block, page order, scanned pages skipped whole */
export function flattenProofreadBlocks(doc: PdfParsedDoc): PdfProofreadBlockRef[] {
  const out: PdfProofreadBlockRef[] = []
  doc.pages.forEach((p, pageIndex) => {
    if (!p.hasTextLayer) return
    for (const b of p.blocks) {
      if (b.text.trim() !== '') out.push({ page: p.page, pageIndex, text: b.text, range: b.range })
    }
  })
  return out
}

export interface PdfProofreadPassOptions {
  doc: PdfParsedDoc
  /** the parse input the doc was built from: the span→quad mapper needs the
   *  page's text items (doc.pages keeps only the parsed product) */
  pages: PdfPageTextInput[]
  /** index into flattenProofreadBlocks to resume from (flow X02) */
  startIndex?: number
  signal: AbortSignal
  /** one service call per block; runs in the main process (CORS/CSP) */
  detect: (lang: string, text: string, signal: AbortSignal) => Promise<ProofreadDetectResult>
  /** first service failure (401/429/network) ends the pass; the caller shows the line */
  onFatal?: (error: string, status: number) => void
  /** every collected suggestion, in reading order, as it is found */
  onSuggestion?: (s: PdfProofreadSuggestion) => void
  /** the block counter, called after every block settles */
  onProgress: (done: number, total: number) => void
}

export interface PdfProofreadPassResult {
  /** 'stopped' when the signal aborted or a fatal service error ended the pass */
  status: 'done' | 'stopped'
  /** the block to resume from */
  next: number
  found: number
  /** service calls that failed */
  errors: number
  /** pages skipped for having no text layer (scanned) */
  skippedPages: number
}

export async function runPdfProofreadPass(
  opts: PdfProofreadPassOptions,
): Promise<PdfProofreadPassResult> {
  const { doc, pages, signal } = opts
  const start = opts.startIndex ?? 0
  const blocks = flattenProofreadBlocks(doc)
  const total = blocks.length
  let next = start
  let found = 0
  let errors = 0
  let fatal = false
  const skippedPages = doc.pages.filter((p) => !p.hasTextLayer).length
  for (let i = start; i < blocks.length; i++) {
    if (signal.aborted) break
    next = i
    const block = blocks[i]!
    const lang = proofreadLangHint(block.text)
    const result = await opts.detect(lang, block.text, signal)
    if (signal.aborted) break
    if (!result.ok) {
      errors++
      if (!fatal) {
        fatal = true
        opts.onFatal?.(result.error ?? `HTTP ${result.status}`, result.status)
      }
      break
    }
    const source = pages[block.pageIndex]
    for (const e of detectEdits(block.text, result.errors ?? [])) {
      const raw = (typeof e.error === 'object' && e.error !== null ? e.error : {}) as {
        original?: unknown
        correction?: unknown
      }
      const original =
        typeof raw.original === 'string' ? raw.original : block.text.slice(e.start, e.end)
      const correction = typeof raw.correction === 'string' ? raw.correction : e.text
      found++
      opts.onSuggestion?.({
        id: found - 1,
        page: block.page,
        pageIndex: block.pageIndex,
        paraText: block.text,
        start: e.start,
        end: e.end,
        original,
        correction,
        error: e.error,
        lang,
        typeKey: errorTypeLabelKey(e.error),
        quads: source ? quadsForRange(source, block.range, e.start, e.end) : [],
        feedback: {
          error: e.error,
          original,
          correction,
          lang,
          paraText: block.text,
          from: block.range[0] + e.start,
          to: block.range[0] + e.end,
          reported: false,
        },
      })
    }
    next = i + 1
    opts.onProgress(next, total)
  }
  return { status: signal.aborted || fatal ? 'stopped' : 'done', next, found, errors, skippedPages }
}
