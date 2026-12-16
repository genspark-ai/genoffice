/**
 * One conversion spread over several PDFium instances (one per worker), with
 * the same output as extractIrDocument.
 *
 * Each worker owns a contiguous range of pages and a PdfRangeSession over its
 * own copy of the document. The coordinator (extractIrDocumentParallel)
 * holds only what crosses page boundaries:
 *
 *  1. extract: every worker extracts its pages and reports their band lines
 *     (furnitureBandLines), each char named by its index on its page;
 *  2. the coordinator decides the furniture over the whole document
 *     (decideFurniture) and sends each worker the char indices to drop;
 *  3. analyze: every worker analyzes its pages as if no ordered list were
 *     open at its first page;
 *  4. in page order, the coordinator checks that assumption against the
 *     list state the previous range really ended with. Where a list was
 *     open, the worker replays its first pages with that state, until a
 *     page ends in the same state the assumed run did (usually one page);
 *  5. the document-level passes (finishDocument) run over all pages.
 *
 * List run ids only need to be unique: the rebuild maps (page, run id) to
 * a numbering instance in the order it meets them, so each worker draws ids
 * from its own block and replays draw fresh ones.
 */
import { decideFurniture, furnitureBandLines, type PageBandLines } from './analyze/furniture'
import type { ListSeq } from './analyze/lists'
import { readyTextCore } from './analyze/text-core'
import {
  extractPage,
  openPdfDocument,
  readDocMetadata,
  type ExtractedPage,
  type OpenPdfDocument,
  type PdfiumModule,
} from './extract'
import type { PdfChar } from './ir'
import {
  checkedPageCount,
  extractOptionsOf,
  finishDocument,
  finishPage,
  furniturePageOf,
  furnitureWarning,
  type ConvertOptions,
  type FinishedPage,
  type IrDocument,
} from './pipeline'

/** the conversion options a range worker needs: plain data, nothing callable */
export type RangeOptions = Pick<
  ConvertOptions,
  'renderScale' | 'password' | 'maxPages' | 'cellData' | 'absoluteLayout'
>

/** an ordered list run left open at a page's end (ListSeq.lastOrdered) */
export type OpenListRun = ListSeq['lastOrdered']

/** run ids a worker may draw before running into the next worker's block */
const RUN_ID_BLOCK = 1e9

/** the pages [from, to) worker `index` of `count` takes, of `total` */
export function pageRange(
  total: number,
  index: number,
  count: number,
): { from: number; to: number } {
  return {
    from: Math.floor((total * index) / count),
    to: Math.floor((total * (index + 1)) / count),
  }
}

export interface RangeOpened {
  total: number
  from: number
  to: number
}

export interface RangeExtracted {
  /** per page of the range: its band lines and their chars' indices on the page */
  pages: Array<{ bands: PageBandLines; top: number[][]; bottom: number[][] }>
  chars: number
}

export interface RangeAnalyzeInput {
  /** per page of the range: indices of the chars furniture detection drops */
  drop: number[][]
  /** chars in the whole document (readyTextCore) */
  totalChars: number
}

export interface RangePage extends FinishedPage {
  /** the ordered list run open after this page */
  listOut: OpenListRun
}

/** The pages one worker converts, over its own open copy of the document. */
export class PdfRangeSession {
  private open: OpenPdfDocument | null = null
  private from = 0
  private to = 0
  private extracted: ExtractedPage[] = []
  private drop: number[][] = []
  private listSeq: ListSeq

  /** the file until start() hands it to PDFium, which keeps its own copy */
  private pdf: Uint8Array | null

  constructor(
    private readonly m: PdfiumModule,
    pdf: Uint8Array,
    private readonly options: RangeOptions,
    private readonly index: number,
    private readonly count: number,
  ) {
    this.listSeq = { next: index * RUN_ID_BLOCK }
    this.pdf = pdf
  }

  /** load the document; throws PdfLoadError as extractIrDocument does */
  start(): RangeOpened {
    if (!this.pdf) throw new Error('range session already started')
    this.open = openPdfDocument(this.m, this.pdf, this.options.password)
    // PDFium reads its own copy from here on: a worker holds the file once
    this.pdf = null
    const total = checkedPageCount(this.m, this.open.doc, this.options.maxPages)
    ;({ from: this.from, to: this.to } = pageRange(total, this.index, this.count))
    return { total, from: this.from, to: this.to }
  }

  private get doc(): number {
    if (!this.open) throw new Error('range session is not open')
    return this.open.doc
  }

  extract(onPage?: () => void): RangeExtracted {
    const pages: RangeExtracted['pages'] = []
    let chars = 0
    for (let i = this.from; i < this.to; i++) {
      const page = extractPage(this.m, this.doc, i, extractOptionsOf(this.options))
      this.extracted.push(page)
      chars += page.chars.length
      const bands = this.options.absoluteLayout
        ? null
        : furnitureBandLines(furniturePageOf(page), i)
      const indexOf = new Map<PdfChar, number>()
      page.chars.forEach((c, k) => indexOf.set(c, k))
      const indices = (lines: NonNullable<PageBandLines>['top']) =>
        lines.map((line) => line.chars.map((c) => indexOf.get(c)!))
      pages.push({
        bands,
        top: bands ? indices(bands.top) : [],
        bottom: bands ? indices(bands.bottom) : [],
      })
      onPage?.()
    }
    return { pages, chars }
  }

  private dropFurniture(page: ExtractedPage, at: number): void {
    const drop = this.drop[at]
    if (!drop || drop.length === 0) return
    const gone = new Set(drop)
    page.chars = page.chars.filter((_, k) => !gone.has(k))
  }

  /** every page of the range, assuming no ordered list is open at its first */
  analyze(input: RangeAnalyzeInput, onPage?: () => void): RangePage[] {
    readyTextCore(input.totalChars)
    this.drop = input.drop
    const out: RangePage[] = []
    for (let i = this.from; i < this.to; i++) {
      const page = this.extracted[i - this.from]!
      this.dropFurniture(page, i - this.from)
      out.push(this.finish(i, page))
      onPage?.()
    }
    // analysis consumed them; a replay extracts its pages again
    this.extracted = []
    return out
  }

  private finish(i: number, page: ExtractedPage): RangePage {
    const done = finishPage(this.m, this.doc, i, page, this.options, this.listSeq)
    return { ...done, listOut: copyRun(this.listSeq.lastOrdered) }
  }

  /**
   * Analyze the range's first pages again with the list run the previous
   * range really left open, until a page ends in the state `assumed` (the
   * pages' listOut from analyze) recorded for it: from there on the
   * assumed analysis stands. Returns the replayed pages.
   */
  replay(incoming: OpenListRun, assumed: OpenListRun[]): RangePage[] {
    const out: RangePage[] = []
    // fresh run ids: past every id the assumed analysis drew
    this.listSeq.lastOrdered = copyRun(incoming)
    for (let i = this.from; i < this.to; i++) {
      const page = extractPage(this.m, this.doc, i, extractOptionsOf(this.options))
      this.dropFurniture(page, i - this.from)
      const done = this.finish(i, page)
      out.push(done)
      if (sameRun(done.listOut, assumed[i - this.from])) break
    }
    return out
  }

  /** the document's metadata (finishDocument) */
  metadata(): ReturnType<typeof readDocMetadata> {
    return readDocMetadata(this.m, this.doc)
  }

  close(): void {
    this.open?.close()
    this.open = null
    this.extracted = []
  }
}

const copyRun = (run: OpenListRun): OpenListRun => (run ? { ...run } : undefined)

/**
 * Whether two open runs lead the next page to the same analysis. The run id
 * is left out: it only has to differ from every other run, and the rebuild
 * never relates ids across pages.
 */
function sameRun(a: OpenListRun, b: OpenListRun): boolean {
  if (!a || !b) return a === b
  return a.value === b.value && a.style === b.style && a.level === b.level && a.start === b.start
}

/**
 * A PdfRangeSession driven from another thread: the same calls, answered
 * asynchronously. `onPage` reports each page a call finishes.
 */
export interface RangeWorker {
  start(): Promise<RangeOpened>
  extract(onPage?: () => void): Promise<RangeExtracted>
  analyze(input: RangeAnalyzeInput, onPage?: () => void): Promise<RangePage[]>
  replay(incoming: OpenListRun, assumed: OpenListRun[]): Promise<RangePage[]>
  metadata(): Promise<ReturnType<typeof readDocMetadata>>
  close(): void
}

/**
 * A session in this thread, as a RangeWorker (the coordinator's own share,
 * and tests). Each call yields before its synchronous work, so a caller
 * starting every worker at once posts the other workers' calls first.
 */
export function localRangeWorker(session: PdfRangeSession): RangeWorker {
  const later = <T>(work: () => T): Promise<T> => Promise.resolve().then(work)
  return {
    start: () => later(() => session.start()),
    extract: (onPage) => later(() => session.extract(onPage)),
    analyze: (input, onPage) => later(() => session.analyze(input, onPage)),
    replay: (incoming, assumed) => later(() => session.replay(incoming, assumed)),
    metadata: () => later(() => session.metadata()),
    close: () => session.close(),
  }
}

/**
 * extractIrDocument over range workers, worker i taking the pages
 * pageRange(total, i, workers.length). The workers are closed on return.
 */
export async function extractIrDocumentParallel(
  workers: RangeWorker[],
  opts: Pick<ConvertOptions, 'cellData' | 'absoluteLayout' | 'onProgress'>,
): Promise<IrDocument> {
  try {
    const opened = await Promise.all(workers.map((w) => w.start()))
    const total = opened[0]!.total
    let done = 0
    const tick = () => opts.onProgress?.(++done, 2 * total)

    const extracted = await Promise.all(workers.map((w) => w.extract(tick)))
    const totalChars = extracted.reduce((n, r) => n + r.chars, 0)

    // furniture over the whole document, from the band lines alone
    const bands: PageBandLines[] = []
    const indicesOf = new Map<PdfChar[], number[]>()
    for (const range of extracted) {
      for (const page of range.pages) {
        bands.push(page.bands)
        page.bands?.top.forEach((line, k) => indicesOf.set(line.chars, page.top[k]!))
        page.bands?.bottom.forEach((line, k) => indicesOf.set(line.chars, page.bottom[k]!))
      }
    }
    const decision = opts.absoluteLayout
      ? { dropLines: bands.map(() => []), droppedLines: 0, hf: [] }
      : decideFurniture(bands, { keepUnemitted: opts.cellData === true })
    const dropOf = (page: number): number[] =>
      decision.dropLines[page]!.flatMap((line) => indicesOf.get(line.chars)!)

    const analyzed = await Promise.all(
      workers.map((w, k) => {
        const { from, to } = opened[k]!
        const drop = Array.from({ length: to - from }, (_, j) => dropOf(from + j))
        return w.analyze({ drop, totalChars }, tick)
      }),
    )

    // in page order: replace the pages whose assumed list state was wrong
    let open: OpenListRun = undefined
    for (let k = 0; k < workers.length; k++) {
      const pages = analyzed[k]!
      if (pages.length === 0) continue
      if (open !== undefined) {
        const replayed = await workers[k]!.replay(
          open,
          pages.map((p) => p.listOut),
        )
        pages.splice(0, replayed.length, ...replayed)
      }
      open = pages[pages.length - 1]!.listOut
    }

    const pages = analyzed.flat()
    const irPages = pages.map((p) => p.page)
    const warnings: string[] = []
    const note = furnitureWarning(decision.droppedLines)
    if (note) warnings.push(note)
    for (const p of pages) warnings.push(...p.warnings)
    finishDocument(irPages, await workers[0]!.metadata(), opts)
    return {
      irPages,
      warnings,
      pageResults: pages.map((p) => p.result),
      furnitureHf: decision.hf,
    }
  } finally {
    for (const w of workers) w.close()
  }
}
