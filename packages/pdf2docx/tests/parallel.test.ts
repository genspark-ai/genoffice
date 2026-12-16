/**
 * The parallel conversion against the sequential one: the same IR (up to the
 * numbering of list run ids, which only have to be unique) and the same
 * document.xml / numbering.xml, for every split of the pages into ranges.
 * Every call between coordinator and range worker goes through
 * structuredClone, as a postMessage to a worker would.
 */
import { describe, expect, it } from 'vitest'
import { unzipSync, strFromU8 } from 'fflate'
import {
  convertPdfToDocx,
  convertPdfToDocxParallel,
  extractIrDocument,
  extractIrDocumentParallel,
  localRangeWorker,
  pageRange,
  PdfRangeSession,
  type IrPage,
  type PdfiumModule,
  type RangeWorker,
} from '../src'
import { loadPdfium } from './helpers/wasm'
import {
  buildDenseTablePdf,
  buildDenseTextPdf,
  buildScannedPdf,
  buildTwoColumnPdf,
  buildVectorArtPdf,
} from './helpers/fixtures'

/** a range worker whose every argument and answer is cloned, as across threads */
function clonedWorker(session: PdfRangeSession, replays: { count: number }): RangeWorker {
  const local = localRangeWorker(session)
  const c = structuredClone
  return {
    start: async () => c(await local.start()),
    extract: async (onPage) => c(await local.extract(onPage)),
    analyze: async (input, onPage) => c(await local.analyze(c(input), onPage)),
    replay: async (incoming, assumed) => {
      const pages = c(await local.replay(c(incoming), c(assumed)))
      replays.count += pages.length
      return pages
    },
    metadata: async () => c(await local.metadata()),
    close: () => local.close(),
  }
}

function workersFor(m: PdfiumModule, pdf: Uint8Array, count: number, replays = { count: 0 }) {
  return Array.from({ length: count }, (_, i) =>
    clonedWorker(new PdfRangeSession(m, pdf, {}, i, count), replays),
  )
}

/**
 * Pages whose every boundary cuts a numbered list (one item carries over),
 * under a running header and a page-number footer, then pages of other kinds.
 */
async function buildMixedPdf(): Promise<Uint8Array> {
  const { PDFDocument, StandardFonts } = await import('pdf-lib')
  const doc = await PDFDocument.create()
  const font = await doc.embedFont(StandardFonts.Helvetica)
  let item = 1
  for (let p = 0; p < 9; p++) {
    const page = doc.addPage([612, 792])
    page.drawText('Quarterly Operations Review', { x: 72, y: 750, size: 10, font })
    page.drawText(String(p + 1), { x: 300, y: 40, size: 10, font })
    let y = 700
    if (p > 0) {
      // the item the previous page's list left over
      page.drawText(`${item++}. carried over from the previous page`, { x: 72, y, size: 11, font })
      y -= 30
    }
    for (let k = 0; k < 4; k++) {
      page.drawText(`Paragraph ${k + 1} of page ${p + 1} says something plain.`, {
        x: 72,
        y,
        size: 11,
        font,
      })
      y -= 24
    }
    item = p % 3 === 2 ? 1 : item
    for (let k = 0; k < 3; k++) {
      page.drawText(`${item++}. list item text on page ${p + 1}`, { x: 72, y, size: 11, font })
      y -= 14
    }
  }
  for (const extra of [
    await buildDenseTextPdf(2),
    await buildDenseTablePdf(1),
    await buildTwoColumnPdf(),
    await buildScannedPdf(),
    await buildVectorArtPdf(),
  ]) {
    const src = await PDFDocument.load(extra)
    for (const copied of await doc.copyPages(src, src.getPageIndices())) doc.addPage(copied)
  }
  return doc.save()
}

/** the IR with list run ids renumbered by first appearance on each page */
function normalized(pages: IrPage[]): unknown {
  return pages.map((page) => {
    const ids = new Map<number, number>()
    return JSON.parse(
      JSON.stringify(page, (key, value) => {
        if (key === 'seqId' && typeof value === 'number') {
          if (!ids.has(value)) ids.set(value, ids.size)
          return ids.get(value)
        }
        return value instanceof Uint8Array ? Array.from(value).join(',') : value
      }),
    )
  })
}

const docxParts = (docx: Uint8Array) => {
  const files = unzipSync(docx)
  return {
    document: strFromU8(files['word/document.xml']!),
    numbering: files['word/numbering.xml'] ? strFromU8(files['word/numbering.xml']) : '',
  }
}

describe('parallel conversion', () => {
  it('splits the pages into contiguous ranges covering all of them', () => {
    for (const [total, count] of [
      [10, 3],
      [2, 4],
      [600, 7],
    ] as const) {
      let next = 0
      for (let i = 0; i < count; i++) {
        const { from, to } = pageRange(total, i, count)
        expect(from).toBe(next)
        next = to
      }
      expect(next).toBe(total)
    }
  })

  it('gives the sequential IR for every number of workers', async () => {
    const m = await loadPdfium()
    const pdf = await buildMixedPdf()
    const sequential = extractIrDocument(pdf, { pdfium: m })
    expect(sequential.irPages.length).toBe(15)
    // the fixture means it: lists, furniture and fallbacks all present
    expect(sequential.furnitureHf.length).toBeGreaterThan(0)
    expect(sequential.pageResults.some((r) => r.status !== 'ok')).toBe(true)
    let replayed = 0
    for (const count of [2, 3, 4, 5, 9, 15, 20]) {
      const replays = { count: 0 }
      const progress: number[] = []
      const parallel = await extractIrDocumentParallel(workersFor(m, pdf, count, replays), {
        onProgress: (done, total) => {
          expect(total).toBe(30)
          progress.push(done)
        },
      })
      expect(normalized(parallel.irPages), `${count} workers`).toEqual(
        normalized(sequential.irPages),
      )
      expect(parallel.warnings).toEqual(sequential.warnings)
      expect(parallel.pageResults).toEqual(sequential.pageResults)
      expect(parallel.furnitureHf).toEqual(sequential.furnitureHf)
      expect(progress).toEqual(Array.from({ length: 30 }, (_, i) => i + 1))
      replayed += replays.count
    }
    // range boundaries cut open lists, so the replay path ran
    expect(replayed).toBeGreaterThan(0)
  })

  it('writes the same document and numbering', async () => {
    const m = await loadPdfium()
    const pdf = await buildMixedPdf()
    const sequential = await convertPdfToDocx(pdf, { pdfium: m })
    const parallel = await convertPdfToDocxParallel(workersFor(m, pdf, 4))
    expect(docxParts(parallel.docx)).toEqual(docxParts(sequential.docx))
    expect(parallel.pages).toBe(sequential.pages)
  })

  it('reports a load failure from the workers', async () => {
    const m = await loadPdfium()
    const garbage = new TextEncoder().encode('not a pdf at all')
    await expect(extractIrDocumentParallel(workersFor(m, garbage, 2), {})).rejects.toMatchObject({
      name: 'PdfLoadError',
    })
  })
})
