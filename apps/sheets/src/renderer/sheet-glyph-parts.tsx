/**
 * Shapes shared by the Sheets ribbon's hand-drawn glyphs (sheet-glyphs-*.tsx),
 * so every page, grid and book lines up across the tabs the way Excel's own
 * set does. Same format and rules as the shared Word glyphs
 * (@genoffice/ui/word-glyph): 16 units drawn at 16px or 32 units at 32px, one
 * 1px line on half-unit coordinates, `.wd-f-paper` for every paper surface,
 * badges over a corner with `knock` clearing the gap. The page silhouette is
 * the one the Docs glyphs use, so a page reads the same in every app.
 */

/** the suite's dog-eared page on the 32 grid (Docs' Insert / Layout glyphs) */
export const PAGE = 'M6.5 2.5h13l6 6v21h-19z'
export const FOLD = 'M19.5 2.5v6h6'
/** the same page on the 16 grid */
export const PAGE16 = 'M3.5 1.5h7l3 3v11h-10z'
export const FOLD16 = 'M10.5 1.5v3h3'

/** badge strokes share Docs' New Comment + weight */
export const MARK = { strokeWidth: 1.8 }

/** the page, outline whole */
export function Page() {
  return (
    <>
      <path className="wd-f-paper" d={PAGE} />
      <path d={FOLD} />
    </>
  )
}

export function Page16() {
  return (
    <>
      <path className="wd-f-paper" d={PAGE16} />
      <path d={FOLD16} />
    </>
  )
}

/** the clearance round a stroked badge: the same path, 2 units wider each side */
export function Clear({ d, w = 1.8, solid }: { d: string; w?: number; solid?: boolean }) {
  return <path style={{ fill: solid ? undefined : 'none', strokeWidth: w + 4 }} d={d} />
}

/**
 * A worksheet grid: a paper rectangle ruled into `cols` x `rows` cells, with
 * an optional grey header row (Docs' Insert ▸ Table proportions). Lines fall
 * on half units, so pass whole-unit sizes that divide evenly.
 */
export function Grid({
  x,
  y,
  w,
  h,
  cols,
  rows,
  header = false,
}: {
  x: number
  y: number
  w: number
  h: number
  cols: number
  rows: number
  header?: boolean
}) {
  const cw = w / cols
  const rh = h / rows
  const lines: string[] = []
  for (let c = 1; c < cols; c++) lines.push(`M${x + c * cw} ${y}v${h}`)
  for (let r = 1; r < rows; r++) lines.push(`M${x} ${y + r * rh}h${w}`)
  return (
    <>
      <rect className="wd-f-paper" x={x} y={y} width={w} height={h} />
      {header && (
        <rect className="wd-f-shade" x={x} y={y} width={w} height={rh} style={{ stroke: 'none' }} />
      )}
      <path d={`M${x} ${y}h${w}v${h}h${-w}z${lines.join('')}`} />
    </>
  )
}

/** the 32-unit sheet most Excel glyphs start from: 3 x 3 cells, 3.5-27.5 x 5.5-26.5 */
export function Sheet32({ header = false }: { header?: boolean }) {
  return <Grid x={3.5} y={5.5} w={24} h={21} cols={3} rows={3} header={header} />
}

/** the 16-unit sheet: 2 x 2 cells, 1.5-13.5 x 2.5-14.5 */
export function Sheet16({ header = false }: { header?: boolean }) {
  return <Grid x={1.5} y={2.5} w={12} h={12} cols={2} rows={2} header={header} />
}

/**
 * Excel's Function Library book: a closed book standing upright, its spine
 * at the left; the category mark (`children`) is drawn on the cover.
 */
export const BOOK = 'M7.5 3.5h18v25h-18a2 2 0 0 1-2-2v-21a2 2 0 0 1 2-2z'
export function Book() {
  return (
    <>
      <path className="wd-f-paper" d={BOOK} />
      <path d="M8.5 3.5v25" />
    </>
  )
}
