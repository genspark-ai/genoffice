/**
 * The PDF print dialog's Page Sizing & Handling, as a plan of printed sheets:
 * which source page lands where on each sheet, and how large.
 * Pure geometry in PDF points, origin at the sheet's bottom-left; the main
 * process draws the plan with pdf-lib (print-imposition.ts).
 *
 * - Size: one page per sheet. Fit, Actual size, Shrink oversized pages, or a
 *   custom scale, on the document's own paper or a chosen one.
 * - Multiple: 2, 4, 6, 9 or 16 pages per sheet, in four orders (across or
 *   down, each either way), with an optional border round each page.
 * - Poster: each page enlarged by a tile scale and printed across as many
 *   sheets as it covers, the tiles overlapping by a set margin, with cut marks
 *   and labels (page, row, column) if asked.
 * - Booklet: the pages in saddle-stitch order, two per side of a landscape
 *   sheet, padded with blank pages to a multiple of four; both sides, the
 *   front or the back sides only, a range of sheets, left or right binding.
 */

export type PrintMode = 'size' | 'poster' | 'multiple' | 'booklet'
export type PrintSizing = 'fit' | 'actual' | 'shrink' | 'custom'
/** 'document' = each page's own size; otherwise a paper keyword (a queue's `A4`, `Letter`…) */
export type PrintPaper = string
export type PrintOrientation = 'auto' | 'portrait' | 'landscape'
export type MultipleOrder = 'horizontal' | 'horizontalReversed' | 'vertical' | 'verticalReversed'
export type BookletSubset = 'both' | 'front' | 'back'
export type BookletBinding = 'left' | 'right'

export const PER_SHEET_CHOICES = [2, 4, 6, 9, 16] as const

export interface PrintLayout {
  mode: PrintMode
  sizing: PrintSizing
  /** percent, for sizing 'custom' */
  customScale: number
  perSheet: number
  order: MultipleOrder
  pageBorder: boolean
  bookletSubset: BookletSubset
  binding: BookletBinding
  /** 1-based booklet sheets to print; undefined = from the first / to the last */
  sheetFrom?: number
  sheetTo?: number
  orientation: PrintOrientation
  paper: PrintPaper
  /** the paper's portrait size in points, as Page Setup read it from the printer;
   *  without it a known keyword (A4, Letter…) gives the size */
  paperSize?: PageBox
  /** the user picked the paper; until then it is the printer's default, which by
   *  itself leaves the file to print as it is */
  paperChosen?: boolean
  /** last sheet first */
  reverse: boolean
  /** "Document and Markups": annotations with the Print flag are printed */
  markups: boolean
  /** Poster: the page's enlargement, percent */
  posterScale: number
  /** Poster: how far neighbouring tiles overlap, in points */
  posterOverlap: number
  posterCutMarks: boolean
  posterLabels: boolean
  /** Manual two-sided printing: this pass prints only the front or only the back
   *  sides (booklet sides; otherwise the odd and the even sheets) */
  sidePass?: 'front' | 'back'
  /** the back pass, last sheet first, for printers that stack their output face up */
  backReverse?: boolean
  /** the printer turns the sheets over itself: consecutive sheets are the front and
   *  back of one piece of paper, so Reverse keeps each pair together */
  twoSided?: boolean
}

export const DEFAULT_PRINT_LAYOUT: PrintLayout = {
  mode: 'size',
  sizing: 'fit',
  customScale: 100,
  perSheet: 2,
  order: 'horizontal',
  pageBorder: false,
  bookletSubset: 'both',
  binding: 'left',
  orientation: 'auto',
  paper: 'document',
  reverse: false,
  markups: true,
  posterScale: 200,
  posterOverlap: 0,
  posterCutMarks: false,
  posterLabels: false,
}

/** A page as it shows: its crop box, turned by its /Rotate */
export interface PageBox {
  readonly width: number
  readonly height: number
}

/** One page on a sheet: its displayed box at (x, y), scaled by `scale` */
export interface SheetItem {
  /** index into the page list the plan was made from */
  page: number
  x: number
  y: number
  scale: number
}

export interface PlannedSheet {
  width: number
  height: number
  items: SheetItem[]
  /** border rectangles round the placed pages (Multiple's "Print page border") */
  borders: { x: number; y: number; width: number; height: number }[]
  /** Poster cut marks: where the next tile's overlap begins */
  lines?: { x1: number; y1: number; x2: number; y2: number }[]
  /** Poster labels: page, row and column of the tile */
  label?: { x: number; y: number; text: string }
}

/** Paper sizes in points, portrait, for keywords without a size from the printer */
const PAPER: Record<string, PageBox> = {
  A4: { width: 595.28, height: 841.89 },
  A3: { width: 841.89, height: 1190.55 },
  A5: { width: 419.53, height: 595.28 },
  Letter: { width: 612, height: 792 },
  Legal: { width: 612, height: 1008 },
}

/** Whether the layout prints the file exactly as it is: each page on its own paper,
 *  unscaled. The printer's default paper the dialog shows does not count as a
 *  choice; only a paper the user picked lays the pages out again. */
export function isPlainLayout(layout: PrintLayout): boolean {
  return (
    layout.mode === 'size' &&
    (layout.paper === 'document' || !layout.paperChosen) &&
    layout.orientation === 'auto' &&
    (layout.sizing !== 'custom' || layout.customScale === 100) &&
    !layout.reverse &&
    layout.markups &&
    layout.sidePass === undefined
  )
}

/** A paper a printer offers, as far as the layout needs it */
export interface PrinterPaper {
  readonly name: string
  readonly width: number
  readonly height: number
}

/** A printer's papers arrived: the layout shows its default paper, unless the user
 *  already picked one it has, or each page's own size */
export function withPrinterPapers(
  layout: PrintLayout,
  sizes: readonly PrinterPaper[],
  defaultName: string | undefined,
): PrintLayout {
  if (
    layout.paperChosen &&
    (layout.paper === 'document' || sizes.some((p) => p.name === layout.paper))
  )
    return layout
  const paper = sizes.find((p) => p.name === defaultName) ?? sizes[0]
  if (!paper) return layout
  const { paperChosen: _chosen, ...rest } = layout
  return { ...rest, paper: paper.name, paperSize: { width: paper.width, height: paper.height } }
}

/** The user's own paper: a printer paper, or 'document' for each page's own size */
export function withChosenPaper(
  layout: PrintLayout,
  paper: PrinterPaper | 'document',
): PrintLayout {
  if (paper === 'document') {
    const { paperSize: _size, ...rest } = layout
    return { ...rest, paper: 'document', paperChosen: true }
  }
  return {
    ...layout,
    paper: paper.name,
    paperSize: { width: paper.width, height: paper.height },
    paperChosen: true,
  }
}

function portrait(box: PageBox): PageBox {
  return box.width <= box.height ? box : { width: box.height, height: box.width }
}

function oriented(box: PageBox, landscape: boolean): PageBox {
  const p = portrait(box)
  return landscape ? { width: p.height, height: p.width } : p
}

/** The paper for `page`: the page's own size, or the chosen paper */
function paperFor(layout: PrintLayout, page: PageBox): PageBox {
  if (layout.paper === 'document') return page
  return layout.paperSize ?? PAPER[layout.paper] ?? page
}

/** The scale one page takes in a box of the given size */
export function sizingScale(
  page: PageBox,
  box: PageBox,
  sizing: PrintSizing,
  customScale: number,
): number {
  const fit = Math.min(box.width / page.width, box.height / page.height)
  if (sizing === 'fit') return fit
  if (sizing === 'actual') return 1
  if (sizing === 'shrink') return Math.min(1, fit)
  return Math.min(Math.max(customScale, 1), 1000) / 100
}

function centred(
  page: number,
  box: PageBox,
  inBox: { x: number; y: number; w: number; h: number },
  scale: number,
): SheetItem {
  return {
    page,
    x: inBox.x + (inBox.w - box.width * scale) / 2,
    y: inBox.y + (inBox.h - box.height * scale) / 2,
    scale,
  }
}

function planSize(pages: readonly PageBox[], layout: PrintLayout): PlannedSheet[] {
  return pages.map((page, index) => {
    const landscape =
      layout.orientation === 'auto' ? page.width > page.height : layout.orientation === 'landscape'
    const paper =
      layout.paper === 'document' && layout.orientation === 'auto'
        ? page
        : oriented(paperFor(layout, page), landscape)
    const scale = sizingScale(page, paper, layout.sizing, layout.customScale)
    return {
      width: paper.width,
      height: paper.height,
      items: [centred(index, page, { x: 0, y: 0, w: paper.width, h: paper.height }, scale)],
      borders: [],
    }
  })
}

/** The one paper a printer job has, for sheets that start with `first`. Stated
 *  portrait, as it lies in the tray: a wide custom paper is left to the driver,
 *  which may fall back to its own default (genoffice#3250). */
export function jobPaper(first: PageBox): PageBox {
  return portrait(first)
}

/** A page or laid-out sheet on the job's paper, as the sheet is read */
export interface JobPaperPlacement {
  /** turned a quarter counter-clockwise on the paper: its top lies along the paper's left edge */
  rotate: boolean
  scale: number
  /** the paper, turned with the page */
  sheet: PageBox
  /** the page's top-left corner on `sheet` */
  x: number
  y: number
}

/** How `page` goes onto `paper`: turned when the two differ in orientation, then
 *  fitted, against the paper's top edge and centred across it (where the print
 *  stylesheet puts the page image). */
export function placeOnJobPaper(page: PageBox, paper: PageBox): JobPaperPlacement {
  const rotate =
    page.width !== page.height &&
    paper.width !== paper.height &&
    page.width > page.height !== paper.width > paper.height
  const sheet = rotate ? { width: paper.height, height: paper.width } : paper
  const scale = sizingScale(page, sheet, 'fit', 100)
  const across =
    (rotate ? sheet.height - page.height * scale : sheet.width - page.width * scale) / 2
  return rotate
    ? { rotate, scale, sheet, x: sheet.width - page.width * scale, y: across }
    : { rotate, scale, sheet, x: across, y: 0 }
}

/** Columns and rows for `perSheet` pages on a portrait or landscape sheet */
export function multipleGrid(perSheet: number, landscape: boolean): { cols: number; rows: number } {
  const square = Math.round(Math.sqrt(perSheet))
  if (square * square === perSheet) return { cols: square, rows: square }
  // 2 and 6: the long side of the sheet takes the larger count
  const long = perSheet === 2 ? 2 : 3
  const short = perSheet / long
  return landscape ? { cols: long, rows: short } : { cols: short, rows: long }
}

/** The cell (column, row from the top) the i-th page of a sheet takes */
export function multipleCell(
  i: number,
  cols: number,
  rows: number,
  order: MultipleOrder,
): { col: number; row: number } {
  const across = order === 'horizontal' || order === 'horizontalReversed'
  const col = across ? i % cols : Math.floor(i / rows)
  const row = across ? Math.floor(i / cols) : i % rows
  const reversed = order === 'horizontalReversed' || order === 'verticalReversed'
  return { col: reversed ? cols - 1 - col : col, row }
}

function planMultiple(pages: readonly PageBox[], layout: PrintLayout): PlannedSheet[] {
  if (pages.length === 0) return []
  const perSheet = (PER_SHEET_CHOICES as readonly number[]).includes(layout.perSheet)
    ? layout.perSheet
    : 2
  const first = pages[0]!
  const base = paperFor(layout, first)
  const sheetFor = (landscape: boolean) => oriented(base, landscape)
  const fitIn = (landscape: boolean) => {
    const sheet = sheetFor(landscape)
    const { cols, rows } = multipleGrid(perSheet, landscape)
    return sizingScale(
      first,
      { width: sheet.width / cols, height: sheet.height / rows },
      'fit',
      100,
    )
  }
  const landscape =
    layout.orientation === 'auto' ? fitIn(true) > fitIn(false) : layout.orientation === 'landscape'
  const sheet = sheetFor(landscape)
  const { cols, rows } = multipleGrid(perSheet, landscape)
  const cellW = sheet.width / cols
  const cellH = sheet.height / rows
  const out: PlannedSheet[] = []
  for (let start = 0; start < pages.length; start += perSheet) {
    const planned: PlannedSheet = {
      width: sheet.width,
      height: sheet.height,
      items: [],
      borders: [],
    }
    for (let i = 0; i < perSheet && start + i < pages.length; i++) {
      const page = pages[start + i]!
      const { col, row } = multipleCell(i, cols, rows, layout.order)
      const cell = { x: col * cellW, y: sheet.height - (row + 1) * cellH, w: cellW, h: cellH }
      const item = centred(
        start + i,
        page,
        cell,
        sizingScale(page, { width: cellW, height: cellH }, 'fit', 100),
      )
      planned.items.push(item)
      if (layout.pageBorder)
        planned.borders.push({
          x: item.x,
          y: item.y,
          width: page.width * item.scale,
          height: page.height * item.scale,
        })
    }
    out.push(planned)
  }
  return out
}

/**
 * Saddle-stitch order: for `pageCount` pages padded to a multiple of four,
 * the pages on the left and right of each sheet's front and back (0-based;
 * an index at or past `pageCount` is a blank). Folded and stacked, the
 * sheets read 1, 2, 3 … in order. Right binding mirrors every side.
 */
export function bookletSides(
  pageCount: number,
  binding: BookletBinding = 'left',
): { front: [number, number]; back: [number, number] }[] {
  const total = Math.max(4, Math.ceil(pageCount / 4) * 4)
  const sheets: { front: [number, number]; back: [number, number] }[] = []
  for (let i = 0; i < total / 4; i++) {
    const front: [number, number] = [total - 1 - 2 * i, 2 * i]
    const back: [number, number] = [2 * i + 1, total - 2 - 2 * i]
    sheets.push(
      binding === 'right'
        ? { front: [front[1], front[0]], back: [back[1], back[0]] }
        : { front, back },
    )
  }
  return sheets
}

/** The booklet sheets to print out of `sheets`, 1-based inclusive: a range kept from
 *  a longer selection is held to the sheets there are, From and To in order */
export function bookletSheetRange(
  layout: Pick<PrintLayout, 'sheetFrom' | 'sheetTo'>,
  sheets: number,
): { from: number; to: number } {
  const held = (n: number) => Math.min(sheets, Math.max(1, Math.floor(n)))
  const a = held(layout.sheetFrom ?? 1)
  const b = held(layout.sheetTo ?? sheets)
  return { from: Math.min(a, b), to: Math.max(a, b) }
}

function planBooklet(pages: readonly PageBox[], layout: PrintLayout): PlannedSheet[] {
  if (pages.length === 0) return []
  const sheet = oriented(paperFor(layout, pages[0]!), true)
  const half = sheet.width / 2
  const sides = bookletSides(pages.length, layout.binding)
  const { from, to } = bookletSheetRange(layout, sides.length)
  const side = (pair: [number, number]): PlannedSheet => {
    const planned: PlannedSheet = {
      width: sheet.width,
      height: sheet.height,
      items: [],
      borders: [],
    }
    pair.forEach((index, slot) => {
      const page = pages[index]
      if (!page) return
      const box = { width: half, height: sheet.height }
      planned.items.push(
        centred(
          index,
          page,
          { x: slot * half, y: 0, w: half, h: sheet.height },
          sizingScale(page, box, 'fit', 100),
        ),
      )
    })
    return planned
  }
  const out: PlannedSheet[] = []
  for (let n = from; n <= to; n++) {
    const { front, back } = sides[n - 1]!
    const subset = layout.sidePass ?? layout.bookletSubset
    if (subset !== 'back') out.push(side(front))
    if (subset !== 'front') out.push(side(back))
  }
  return out
}

/** Rows and columns of tiles a page scaled to `width` x `height` takes on `paper` */
export function posterTiles(
  width: number,
  height: number,
  paper: PageBox,
  overlap: number,
): { cols: number; rows: number; stepX: number; stepY: number } {
  const stepX = Math.max(1, paper.width - overlap)
  const stepY = Math.max(1, paper.height - overlap)
  const cols = Math.max(1, Math.ceil((width - overlap) / stepX - 1e-9))
  const rows = Math.max(1, Math.ceil((height - overlap) / stepY - 1e-9))
  return { cols, rows, stepX, stepY }
}

/** The most sheets one poster job tiles into: a small paper under a wide overlap
 *  leaves a step of a point, and the tiles of a page run into the millions */
export const MAX_POSTER_SHEETS = 5000

function planPoster(pages: readonly PageBox[], layout: PrintLayout): PlannedSheet[] {
  const out: PlannedSheet[] = []
  const scale = Math.min(Math.max(layout.posterScale, 1), 1000) / 100
  const overlap = Math.max(0, layout.posterOverlap)
  const tiled = pages.map((page) => {
    const width = page.width * scale
    const height = page.height * scale
    const landscape =
      layout.orientation === 'auto' ? page.width > page.height : layout.orientation === 'landscape'
    const paper = oriented(paperFor(layout, page), landscape)
    return { height, paper, ...posterTiles(width, height, paper, overlap) }
  })
  const total = tiled.reduce((sum, t) => sum + t.cols * t.rows, 0)
  if (total > MAX_POSTER_SHEETS)
    throw new Error(
      `the poster would take ${total} sheets; one print holds at most ${MAX_POSTER_SHEETS}`,
    )
  tiled.forEach(({ height, paper, cols, rows, stepX, stepY }, index) => {
    // tiles run from the top-left corner, row by row
    for (let row = 0; row < rows; row++) {
      for (let col = 0; col < cols; col++) {
        const sheet: PlannedSheet = {
          width: paper.width,
          height: paper.height,
          items: [{ page: index, x: -col * stepX, y: paper.height - height + row * stepY, scale }],
          borders: [],
        }
        if (layout.posterCutMarks && overlap > 0) {
          sheet.lines = []
          if (col < cols - 1) sheet.lines.push({ x1: stepX, y1: 0, x2: stepX, y2: paper.height })
          if (row < rows - 1)
            sheet.lines.push({
              x1: 0,
              y1: paper.height - stepY,
              x2: paper.width,
              y2: paper.height - stepY,
            })
        }
        if (layout.posterLabels)
          sheet.label = { x: 8, y: 8, text: `${index + 1} (${row + 1},${col + 1})` }
        out.push(sheet)
      }
    }
  })
  return out
}

/** Booklet sheets a document of `pageCount` pages folds into */
export function bookletSheetCount(pageCount: number): number {
  return Math.max(1, Math.ceil(pageCount / 4))
}

/** The printed sheets for `pages` (the selected pages, in order) under `layout` */
export function planPrintSheets(pages: readonly PageBox[], layout: PrintLayout): PlannedSheet[] {
  const sheets =
    layout.mode === 'multiple'
      ? planMultiple(pages, layout)
      : layout.mode === 'booklet'
        ? planBooklet(pages, layout)
        : layout.mode === 'poster'
          ? planPoster(pages, layout)
          : planSize(pages, layout)
  if (layout.mode === 'booklet') {
    // a booklet printed on both sides comes as front, back, front, back…: Reverse
    // turns the order of the pieces of paper, each front staying before its back
    const paired = !layout.sidePass && layout.bookletSubset === 'both'
    const ordered = layout.reverse ? reversedInGroups(sheets, paired ? 2 : 1) : sheets
    return passOrder(ordered, layout)
  }
  if (!layout.sidePass && !(layout.twoSided && layout.reverse))
    return layout.reverse ? sheets.reverse() : sheets
  // two-sided: the odd sheets are the fronts, the even ones their backs; a last
  // front without a back gets a blank, so the turned stack stays in step.
  // Reverse turns the order of these pieces of paper, not of the printed sides.
  const paper: [PlannedSheet, PlannedSheet][] = []
  let padding: PlannedSheet | undefined
  for (let i = 0; i < sheets.length; i += 2) {
    const front = sheets[i]!
    const back = sheets[i + 1] ?? {
      width: front.width,
      height: front.height,
      items: [],
      borders: [],
    }
    if (i + 1 >= sheets.length) padding = back
    paper.push([front, back])
  }
  if (layout.reverse) paper.reverse()
  if (layout.sidePass === 'front') return paper.map(([front]) => front)
  if (layout.sidePass === 'back')
    return passOrder(
      paper.map(([, back]) => back),
      layout,
    )
  // the printer turns them over: both sides in order, the blank back of a last
  // piece of paper left out (it prints nothing anyway)
  const sides = paper.flat()
  if (padding && sides[sides.length - 1] === padding) sides.pop()
  return sides
}

/** Whether the back pass of a two-sided print by hand carries any page. Poster
 *  tiles depend on the page sizes, so a poster is taken to have backs. */
export function backPassPrints(pageCount: number, layout: PrintLayout): boolean {
  if (layout.mode === 'poster') return true
  const box = PAPER.A4!
  const pages = Array.from({ length: pageCount }, () => box)
  return planPrintSheets(pages, { ...layout, sidePass: 'back' }).some((s) => s.items.length > 0)
}

/** `sheets` with its groups of `size` in reverse order, each group kept as it was */
function reversedInGroups(sheets: PlannedSheet[], size: number): PlannedSheet[] {
  const out: PlannedSheet[] = []
  for (let start = Math.floor((sheets.length - 1) / size) * size; start >= 0; start -= size)
    out.push(...sheets.slice(start, start + size))
  return out
}

/** the back pass in reverse when asked (booklet backs included) */
function passOrder(sheets: PlannedSheet[], layout: PrintLayout): PlannedSheet[] {
  return layout.sidePass === 'back' && layout.backReverse ? [...sheets].reverse() : sheets
}

function validBox(v: unknown): v is PageBox {
  if (typeof v !== 'object' || v === null) return false
  const { width, height } = v as Record<string, unknown>
  return (
    typeof width === 'number' &&
    typeof height === 'number' &&
    width >= 36 &&
    height >= 36 &&
    width <= 20_000 &&
    height <= 20_000
  )
}

/** The layout fields carried over IPC, checked: anything malformed falls back to the default */
export function sanitizePrintLayout(raw: unknown): PrintLayout {
  const d = DEFAULT_PRINT_LAYOUT
  if (typeof raw !== 'object' || raw === null) return d
  const r = raw as Record<string, unknown>
  const pick = <T extends string>(v: unknown, allowed: readonly T[], fallback: T): T =>
    typeof v === 'string' && (allowed as readonly string[]).includes(v) ? (v as T) : fallback
  const int = (v: unknown, lo: number, hi: number): number | undefined =>
    typeof v === 'number' && Number.isInteger(v) && v >= lo && v <= hi ? v : undefined
  return {
    mode: pick(r.mode, ['size', 'poster', 'multiple', 'booklet'], d.mode),
    sizing: pick(r.sizing, ['fit', 'actual', 'shrink', 'custom'], d.sizing),
    customScale: int(r.customScale, 1, 1000) ?? d.customScale,
    perSheet: int(r.perSheet, 2, 16) ?? d.perSheet,
    order: pick(
      r.order,
      ['horizontal', 'horizontalReversed', 'vertical', 'verticalReversed'],
      d.order,
    ),
    pageBorder: r.pageBorder === true,
    bookletSubset: pick(r.bookletSubset, ['both', 'front', 'back'], d.bookletSubset),
    binding: pick(r.binding, ['left', 'right'], d.binding),
    ...(int(r.sheetFrom, 1, 100_000) !== undefined ? { sheetFrom: r.sheetFrom as number } : {}),
    ...(int(r.sheetTo, 1, 100_000) !== undefined ? { sheetTo: r.sheetTo as number } : {}),
    orientation: pick(r.orientation, ['auto', 'portrait', 'landscape'], d.orientation),
    paper:
      typeof r.paper === 'string' && /^[A-Za-z0-9_.+-]{1,64}$/.test(r.paper) ? r.paper : d.paper,
    ...(validBox(r.paperSize) ? { paperSize: r.paperSize } : {}),
    reverse: r.reverse === true,
    markups: r.markups !== false,
    posterScale: int(r.posterScale, 1, 1000) ?? d.posterScale,
    posterOverlap:
      typeof r.posterOverlap === 'number' && r.posterOverlap >= 0 && r.posterOverlap <= 144
        ? r.posterOverlap
        : d.posterOverlap,
    posterCutMarks: r.posterCutMarks === true,
    posterLabels: r.posterLabels === true,
    ...(r.sidePass === 'front' || r.sidePass === 'back' ? { sidePass: r.sidePass } : {}),
    ...(r.backReverse === true ? { backReverse: true } : {}),
    ...(r.twoSided === true ? { twoSided: true } : {}),
  }
}
