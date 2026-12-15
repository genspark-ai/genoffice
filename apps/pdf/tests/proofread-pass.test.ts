/**
 * The pdf proofread chain's phase-one seams: the search-index glue (baseline
 * vs OCR box conventions, rotated-run drop) and the detect pass (suggestion
 * rows with page + quads, fatal/abort semantics, scanned-page skips). The
 * pure detect helpers themselves are tested in @onedesk/proofread-core.
 */
import { describe, expect, it } from 'vitest'

import { buildParsePages } from '../src/renderer/proofread/glue'
import {
  flattenProofreadBlocks,
  runPdfProofreadPass,
  type PdfProofreadPassOptions,
} from '../src/renderer/proofread/pass'
import { parsePagesLocal, type PdfParsedDoc, type PdfPageTextInput } from '@onedesk/pdf-parse'
import type { ProofreadDetectResult } from '@onedesk/proofread-core'
import type { SearchIndex } from '../src/renderer/search'

/** one 11pt CJK line (the 11-char sentence below, a string literal) at x=100, baseline y */
function pageInput(y: number): PdfPageTextInput {
  const text = '要充分的重视这项工作。'
  return {
    page: 1,
    widthPt: 595,
    heightPt: 842,
    text,
    items: [
      {
        start: 0,
        end: text.length,
        x0: 100,
        x1: 100 + 11 * 11 * 0.5,
        yTop: y + 8.8,
        yBottom: y - 2.2,
        size: 11,
      },
    ],
  }
}

const okErrors = (): ProofreadDetectResult => ({
  ok: true,
  status: 200,
  errors: [
    {
      lang: 'zh',
      error_type: 'grammar',
      span: [3, 12], // the quoted 3-char span, in UTF-8 bytes
      original: '充分的',
      correction: '充分地',
      source: 'llm',
    },
  ],
})

function passOptions(over: Partial<PdfProofreadPassOptions>): PdfProofreadPassOptions {
  const pages = [pageInput(800)]
  const doc: PdfParsedDoc = parsePagesLocal(pages)
  return {
    doc,
    pages,
    signal: new AbortController().signal,
    detect: async () => okErrors(),
    onProgress: () => {},
    ...over,
  }
}

describe('buildParsePages', () => {
  it('treats born-digital y as a baseline and centers the glyph box around it', () => {
    const index: SearchIndex = [
      {
        text: '要充分的重视。',
        lower: '要充分的重视。',
        items: [{ start: 0, end: 7, x: 100, y: 800, w: 38.5, h: 11 }],
      },
    ]
    const out = buildParsePages(index, [{ width: 595, height: 842 }], new Set())
    const it = out[0].items[0]
    expect(out[0].page).toBe(1)
    expect(it.yTop).toBeCloseTo(800 + 8.8)
    expect(it.yBottom).toBeCloseTo(800 - 2.2)
    expect(it.x0).toBe(100)
    expect(it.x1).toBeCloseTo(138.5)
  })

  it('treats an OCR overlay entry y as the box bottom edge', () => {
    const index: SearchIndex = [
      {
        text: '扫描的字。',
        lower: '扫描的字。',
        items: [{ start: 0, end: 5, x: 40, y: 700, w: 55, h: 12 }],
      },
    ]
    const out = buildParsePages(index, [], new Set([0]))
    const it = out[0].items[0]
    expect(it.yBottom).toBe(700)
    expect(it.yTop).toBe(712)
  })

  it('drops rotated runs', () => {
    const index: SearchIndex = [
      {
        text: 'ab',
        lower: 'ab',
        items: [
          { start: 0, end: 1, x: 10, y: 100, w: 5, h: 10, rot: true },
          { start: 1, end: 2, x: 20, y: 100, w: 5, h: 10 },
        ],
      },
    ]
    const out = buildParsePages(index, [], new Set())
    expect(out[0].items).toHaveLength(1)
    expect(out[0].items[0].start).toBe(1)
  })
})

describe('flattenProofreadBlocks', () => {
  it('keeps non-empty blocks in page order and skips textless pages', () => {
    const pages = [
      pageInput(800),
      { page: 2, text: '   ', items: [] },
      { ...pageInput(800), page: 3 },
    ]
    const doc = parsePagesLocal(pages)
    const blocks = flattenProofreadBlocks(doc)
    expect(blocks.map((b) => b.page)).toEqual([1, 3])
  })
})

describe('runPdfProofreadPass', () => {
  it('collects a suggestion with page, quoted span, correction and quads', async () => {
    const suggestions: import('../src/renderer/proofread/pass').PdfProofreadSuggestion[] = []
    const res = await runPdfProofreadPass(passOptions({ onSuggestion: (s) => suggestions.push(s) }))
    expect(res.status).toBe('done')
    expect(res.found).toBe(1)
    const s = suggestions[0]!
    expect(s.page).toBe(1)
    expect(s.paraText).toBe('要充分的重视这项工作。')
    expect(s.original).toBe('充分的')
    expect(s.correction).toBe('充分地')
    expect(s.start).toBe(1) // the span starts at UTF-16 index 1
    expect(s.end).toBe(4)
    expect(s.typeKey).toBe('aiRevTypeGrammar')
    expect(s.lang).toBe('zh')
    // the span's quads clip inside the page's glyph run
    expect(s.quads.length).toBeGreaterThan(0)
    for (const q of s.quads) {
      expect(q).toHaveLength(8)
      expect(q[0]).toBeGreaterThanOrEqual(100)
      expect(q[2]).toBeLessThanOrEqual(100 + 11 * 11 * 0.5 + 0.01)
    }
    // feedback carries the raw error and page-text offsets
    expect(s.feedback.original).toBe('充分的')
    expect(s.feedback.from).toBe(1)
    expect(s.feedback.to).toBe(4)
    expect(s.feedback.reported).toBe(false)
  })

  it('a fatal service error ends the pass once and reports through onFatal', async () => {
    const fatals: string[] = []
    const res = await runPdfProofreadPass(
      passOptions({
        detect: async () => ({ ok: false, status: 401, error: 'login_required' }),
        onFatal: (error) => fatals.push(error),
      }),
    )
    expect(res.status).toBe('stopped')
    expect(res.found).toBe(0)
    expect(fatals).toEqual(['login_required'])
  })

  it('an abort stops collecting and keeps what was found', async () => {
    const controller = new AbortController()
    const suggestions: unknown[] = []
    let calls = 0
    const res = await runPdfProofreadPass(
      passOptions({
        signal: controller.signal,
        detect: async () => {
          calls++
          if (calls === 1) controller.abort()
          return okErrors()
        },
        onSuggestion: (s) => suggestions.push(s),
      }),
    )
    expect(res.status).toBe('stopped')
    // the first block aborted before its call was awaited; nothing landed after
    expect(res.next).toBeLessThanOrEqual(1)
  })

  it('reports scanned pages skipped without a detect call for them', async () => {
    const scanned: PdfPageTextInput = { page: 2, text: ' \n', items: [] }
    const pages = [pageInput(800), scanned]
    const doc = parsePagesLocal(pages)
    let calls = 0
    const res = await runPdfProofreadPass(
      passOptions({
        doc,
        pages,
        detect: async () => {
          calls++
          return okErrors()
        },
      }),
    )
    expect(res.skippedPages).toBe(1)
    expect(calls).toBe(1)
    expect(res.status).toBe('done')
  })

  it('resumes from a block index without re-detecting earlier ones', async () => {
    const two = [pageInput(800), { ...pageInput(700), page: 2 }]
    const doc = parsePagesLocal(two)
    let calls = 0
    const res = await runPdfProofreadPass(
      passOptions({
        doc,
        pages: two,
        startIndex: 1,
        detect: async () => {
          calls++
          return okErrors()
        },
      }),
    )
    expect(calls).toBe(1)
    expect(res.next).toBe(2)
  })
})
