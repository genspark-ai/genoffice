/** Page geometry the reader can pick (#2950): the view width follows the
    paper, and the PDF export prints on the same sheet. 'auto' keeps the
    fixed reading width and the exporter's stock A4. */
export type MarkdownPageSize = 'auto' | 'a4' | 'a4-landscape' | 'letter' | 'letter-landscape'

const PAGE_SIZES: readonly MarkdownPageSize[] = [
  'auto',
  'a4',
  'a4-landscape',
  'letter',
  'letter-landscape',
]

export function normalizeMarkdownPageSize(value: unknown): MarkdownPageSize {
  return PAGE_SIZES.includes(value as MarkdownPageSize) ? (value as MarkdownPageSize) : 'auto'
}

/** Sheet in inches for printToPDF; undefined for 'auto' (the stock A4). */
export function pageSizeInches(size: MarkdownPageSize): { width: number; height: number } | null {
  switch (size) {
    case 'a4':
      return { width: 8.27, height: 11.69 }
    case 'a4-landscape':
      return { width: 11.69, height: 8.27 }
    case 'letter':
      return { width: 8.5, height: 11 }
    case 'letter-landscape':
      return { width: 11, height: 8.5 }
    default:
      return null
  }
}

/** Reading width in px @96dpi so the view shows the picked sheet; null for 'auto'. */
export function pageViewWidthPx(size: MarkdownPageSize): number | null {
  const sheet = pageSizeInches(size)
  return sheet ? Math.round(sheet.width * 96) : null
}
