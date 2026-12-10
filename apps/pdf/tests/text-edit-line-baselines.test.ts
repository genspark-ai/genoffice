// @vitest-environment node
import { PDFDocument, PDFName, StandardFonts } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import { applyTextEdits, loadPdfium } from '../src/main/text-edit'
import type { TextEditInput } from '../src/shared/ipc'

const LINES = [
  'The quick brown fox',
  'jumps over the dog.',
  'A second paragraph',
  'ends right here.',
]
/** Two paragraphs, 14 pt leading inside each and a wider gap between them */
const BASELINES = [700, 686, 650, 636]
const OLD_TEXT = LINES.join(' ')

/** One text object per line, Helvetica 12 at x 50, each drawn with 1 pt character
    spacing: an object the edit keeps carries it along, a redrawn line has none */
async function twoParagraphs(): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const page = doc.addPage([595, 842])
  const font = await doc.embedFont(StandardFonts.Helvetica)
  page.node.setFontDictionary(PDFName.of('F1'), font.ref)
  const ops = LINES.map((l, i) => `BT /F1 12 Tf 1 Tc 1 0 0 1 50 ${BASELINES[i]} Tm (${l}) Tj ET`)
  page.node.set(
    PDFName.of('Contents'),
    doc.context.register(doc.context.flateStream(ops.join('\n'))),
  )
  return doc.save({ useObjectStreams: false })
}

interface Char {
  ch: string
  x: number
  y: number
}

/** Page chars (synthesized ones left out) with their origins */
async function chars(bytes: Uint8Array): Promise<Char[]> {
  const m = await loadPdfium()
  const ptr = m._malloc(bytes.length)
  m.HEAPU8.set(bytes, ptr)
  const doc = m._FPDF_LoadMemDocument(ptr, bytes.length, 0)
  const page = m._FPDF_LoadPage(doc, 0)
  const textPage = m._FPDFText_LoadPage(page)
  const buf = m._malloc(16)
  try {
    const out: Char[] = []
    for (let i = 0; i < m._FPDFText_CountChars(textPage); i++) {
      if (m._FPDFText_IsGenerated(textPage, i)) continue
      m._FPDFText_GetText(textPage, i, 1, buf)
      const ch = String.fromCharCode(m.HEAPU8[buf]! | (m.HEAPU8[buf + 1]! << 8))
      m._FPDFText_GetCharOrigin(textPage, i, buf, buf + 8)
      out.push({ ch, x: m.HEAPF64[buf >> 3]!, y: m.HEAPF64[(buf >> 3) + 1]! })
    }
    return out
  } finally {
    m._free(buf)
    m._FPDFText_ClosePage(textPage)
    m._FPDF_ClosePage(page)
    m._FPDF_CloseDocument(doc)
    m._free(ptr)
  }
}

/** Visual lines top to bottom: text, baseline and the chars in x order */
async function lines(bytes: Uint8Array): Promise<{ text: string; y: number; chars: Char[] }[]> {
  const rows: Char[][] = []
  for (const c of await chars(bytes)) {
    if (c.ch.trim() === '') continue
    const row = rows.find((r) => Math.abs(r[0]!.y - c.y) < 0.5)
    if (row) row.push(c)
    else rows.push([c])
  }
  return rows
    .sort((a, b) => b[0]!.y - a[0]!.y)
    .map((r) => {
      const sorted = [...r].sort((a, b) => a.x - b.x)
      return { text: sorted.map((c) => c.ch).join(''), y: sorted[0]!.y, chars: sorted }
    })
}

const blockEdit = (newText: string, extra: Partial<TextEditInput> = {}): TextEditInput => ({
  pageIndex: 0,
  rect: [45, 630, 300, 712],
  oldText: OLD_TEXT,
  newText,
  fontSize: 12,
  origin: [50, 700],
  lineLeading: 14,
  ...extra,
})

const squash = (s: string) => s.replace(/\s+/g, '')

async function apply(bytes: Uint8Array, edit: TextEditInput) {
  const result = await applyTextEdits(bytes, [edit])
  expect(result.skipped).toEqual([])
  return lines(result.bytes)
}

function expectOnBaselines(got: { text: string; y: number }[], texts: string[], ys: number[]) {
  expect(got.map((l) => l.text)).toEqual(texts.map(squash))
  got.forEach((l, i) => {
    expect(Math.abs(l.y - ys[i]!)).toBeLessThanOrEqual(0.2)
  })
}

describe('paragraph edits with listed line baselines', () => {
  it('keeps the paragraph gap when a word changes (full redraw)', async () => {
    const newLines = ['The quick red fox', ...LINES.slice(1)]
    // A whole-edit size override takes the full-redraw path
    const got = await apply(
      await twoParagraphs(),
      blockEdit(newLines.join('\n'), { newFontSize: 12, lineBaselines: BASELINES }),
    )
    expectOnBaselines(got, newLines, BASELINES)
  })

  it('puts an added line on its own baseline and moves the next paragraph down', async () => {
    const newLines = [
      'The quick brown fox',
      'jumps over the lazy',
      'sleeping dog.',
      ...LINES.slice(2),
    ]
    const ys = [700, 686, 672, 636, 622]
    const got = await apply(
      await twoParagraphs(),
      blockEdit(newLines.join('\n'), { newFontSize: 12, lineBaselines: ys }),
    )
    expectOnBaselines(got, newLines, ys)
  })

  it('honours the listed baselines on the object-preserving path', async () => {
    const newLines = [
      'The quick brown fox',
      'jumps over the lazy',
      'sleeping dog.',
      ...LINES.slice(2),
    ]
    const ys = [700, 686, 672, 636, 622]
    const got = await apply(
      await twoParagraphs(),
      blockEdit(newLines.join('\n'), { lineBaselines: ys }),
    )
    expectOnBaselines(got, newLines, ys)
    // The second paragraph's objects were kept and moved: their 1 pt character
    // spacing survives (a redrawn line would set its glyphs at the bare advance)
    const kept = got[3]!.chars
    const bare = (await PDFDocument.create()).embedStandardFont(StandardFonts.Helvetica)
    // "A second…": 's' then 'e' (the first pair straddles the skipped space)
    const [a, b] = [kept[1]!, kept[2]!]
    expect(b.x - a.x).toBeCloseTo(bare.widthOfTextAtSize(a.ch, 12) + 1, 1)
  })

  it('steps one leading below the previous line where an entry is missing', async () => {
    const newLines = ['The quick red fox', ...LINES.slice(1)]
    // Entries 1 and 3 left out: each steps one leading below the line above
    const listed: number[] = [700]
    listed[2] = 650
    const got = await apply(
      await twoParagraphs(),
      blockEdit(newLines.join('\n'), { newFontSize: 12, lineBaselines: listed }),
    )
    expectOnBaselines(got, newLines, [700, 686, 650, 636])
  })

  it('steps the leading uniformly without listed baselines, as before', async () => {
    const newLines = ['The quick red fox', ...LINES.slice(1)]
    const redraw = await apply(
      await twoParagraphs(),
      blockEdit(newLines.join('\n'), { newFontSize: 12 }),
    )
    expectOnBaselines(redraw, newLines, [700, 686, 672, 658])
    const preserved = await apply(await twoParagraphs(), blockEdit(newLines.join('\n')))
    expectOnBaselines(preserved, newLines, [700, 686, 672, 658])
  })

  it('ignores listed baselines for a fragment match', async () => {
    const doc = await PDFDocument.create()
    const page = doc.addPage([595, 842])
    const font = await doc.embedFont(StandardFonts.Helvetica)
    page.drawText('Total due 100 USD', { x: 50, y: 700, size: 12, font })
    const bytes = await doc.save({ useObjectStreams: false })
    const x = 50 + font.widthOfTextAtSize('Total due ', 12)
    const got = await apply(bytes, {
      pageIndex: 0,
      rect: [x - 1, 696, x + font.widthOfTextAtSize('100', 12) + 1, 710],
      oldText: '100',
      newText: '250',
      fontSize: 12,
      origin: [x, 700],
      lineLeading: 14,
      lineBaselines: [600],
    })
    expectOnBaselines(got, ['Total due 250 USD'], [700])
    expect(got[0]!.chars[0]!.x).toBeCloseTo(50, 1)
  })
})
