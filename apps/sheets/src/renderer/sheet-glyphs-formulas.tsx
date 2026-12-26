import type { Glyph } from '@genoffice/ui/word-glyph'
import { Book, Clear, Grid, MARK, Page, Sheet16, Sheet32 } from './sheet-glyph-parts'

/**
 * Excel for Mac's Formulas tab and View ▸ Workbook Views / Zoom / Freeze
 * glyphs, drawn in the suite's line language (see sheet-glyph-parts).
 */

/** text and ruler lines a step lighter than outlines (as Docs) */
const GREY = { opacity: 0.55 }

/** a large italic "fx" on the 32 grid (ink 4.5-27.5 x 4-28) */
const FX =
  'M21.5 5c-1.5-1.3-5-1.2-5.8 2L10.3 25.5c-.8 2.8-3.8 3-5.3 1.8M10 12.5h8.5' +
  'M17.5 13.5c1.5 0 2 1 2.5 2.5l2.5 8c.5 1.5 1.2 2.5 3 2.5' +
  'M27.5 13.5c-1.5 0-2.5.5-3.5 2l-5.5 9c-.8 1.3-1.8 2-3 2'
/** the same fx at 0.62, set over the page's lower right (Show Formulas) */
const FX_SMALL = 'translate(11.2 11.5) scale(.62)'
/** a small blue fx on the 16 grid (ink 7.5-14.5 x 8.3-14.8) */
const FX16 =
  'M12 8.5c-.7-.5-1.8-.3-2 .7L9 14c-.2.9-1 1.1-1.5.7M8.7 10.5h2.8M11.5 10.5l3 4M14.5 10.5l-3 4'

/** the cover marks of the eight Function Library books, centred on (17, 16) */
const STAR =
  'M17 10l1.47 3.98 4.24.17-3.33 2.62 1.15 4.08L17 18.5l-3.53 2.35 1.15-4.08-3.33-2.62 4.24-.17z'
const DOLLAR =
  'M17 9.5v13M20.5 12.6c-.3-1.3-1.6-2-3.5-2-2 0-3.5.9-3.5 2.4 0 1.6 1.5 2.2 3.5 2.6s3.5 1 3.5 2.6c0 1.5-1.5 2.4-3.5 2.4-1.9 0-3.2-.7-3.5-2'
const QUESTION = 'M13.8 12.8a3.3 3.3 0 1 1 4.9 2.9c-1.1.6-1.7 1.3-1.7 2.6v1'
const LETTER_A = 'M12.5 22l4.5-12 4.5 12M14.2 17.8h5.6'

/** a tag (outline with a hole), built pointing left round (0,0), turned 45° tip up-left */
const tagPath = (l: number, h: number, n: number) => `M${-l} 0L${-l + n} ${-h}H${l}V${h}H${-l + n}Z`
const TAG32 = tagPath(12, 7, 6)
const TAG16 = tagPath(6, 3.5, 3)
function Tag32() {
  return (
    <g transform="translate(14 14) rotate(45)">
      <path className="wd-f-paper" d={TAG32} />
      <circle cx="-4.5" cy="0" r="2" />
    </g>
  )
}
function Tag16({ x = 7, y = 7 }: { x?: number; y?: number }) {
  return (
    <g transform={`translate(${x} ${y}) rotate(45)`}>
      <path className="wd-f-paper" d={TAG16} />
      <circle cx="-2.2" cy="0" r="1" />
    </g>
  )
}
/** a small upright tag badge on the 16 grid, pointing left */
const TAG_BADGE = 'M8.5 12l2-2.5h4v5h-4z'

/** a calculator on the 32 grid: paper body, blue display, 3 x 3 ink keys */
function Calc32() {
  const keys = []
  for (const y of [14, 18, 22])
    for (const x of [11, 15, 19])
      keys.push(<rect key={`${x}-${y}`} x={x} y={y} width="3" height="3" />)
  return (
    <>
      <rect className="wd-f-paper" x="7.5" y="3.5" width="18" height="25" rx="1.5" />
      <rect className="wd-f-blue-soft wd-s-blue" x="10.5" y="6.5" width="12" height="4" />
      <g style={{ fill: 'currentColor', stroke: 'none' }}>{keys}</g>
    </>
  )
}
/** the same calculator on the 16 grid */
function Calc16() {
  const keys = []
  for (const y of [6, 9, 12])
    for (const x of [4, 7, 10])
      keys.push(<rect key={`${x}-${y}`} x={x} y={y} width="2" height="2" />)
  return (
    <>
      <rect className="wd-f-paper" x="2.5" y="1.5" width="11" height="14" rx="1" />
      <rect className="wd-f-blue" style={{ stroke: 'none' }} x="4" y="3" width="8" height="2" />
      <g style={{ fill: 'currentColor', stroke: 'none' }}>{keys}</g>
    </>
  )
}

/** a book from the Function Library with its category mark on the cover */
const book = (mark: () => ReturnType<Glyph['body']>): Glyph => ({
  box: 32,
  body: () => (
    <>
      <Book />
      {mark()}
    </>
  ),
})

const CHECK = 'M18.5 25l3.5 3.5 8-8.5'
const SNOW = 'M6 2v8M2.54 4l6.92 4M2.54 8l6.92-4'
/** two chain links turned 45° on the 16 grid, round (11.5, 11.5) */
const LINKS16 = (
  <g transform="translate(11.5 11.5) rotate(-45)">
    <rect x="-4.2" y="-1.4" width="5" height="2.8" rx="1.4" />
    <rect x="-.8" y="-1.4" width="5" height="2.8" rx="1.4" />
  </g>
)

export const FORMULAS_GLYPHS = {
  // ---- Formulas ▸ Function Library ----
  insertFunction: {
    box: 32,
    body: () => <path d={FX} />,
  },
  fnRecent: book(() => <path className="wd-f-blue-soft wd-s-blue" d={STAR} />),
  fnFinancial: book(() => <path className="wd-s-green" d={DOLLAR} />),
  fnLogical: book(() => (
    <path className="wd-s-purple" d={`${QUESTION}M17 22v.2`} style={{ strokeWidth: 1.2 }} />
  )),
  fnText: book(() => <path className="wd-s-blue" d={LETTER_A} />),
  fnDateTime: book(() => (
    <>
      <circle className="wd-s-red" cx="17" cy="16" r="5.5" />
      <path className="wd-s-red" d="M17 12.5V16h2.5" />
    </>
  )),
  fnLookup: book(() => (
    <g className="wd-s-blue">
      <circle className="wd-f-paper" cx="16" cy="14.5" r="4" />
      <path style={{ strokeWidth: 1.6 }} d="M19 17.5l3 3" />
    </g>
  )),
  fnMath: book(() => (
    <g className="wd-s-green">
      <ellipse cx="17" cy="16" rx="3.5" ry="6" />
      <path d="M13.5 16h7" />
    </g>
  )),
  fnMore: book(() => (
    <g className="wd-f-red" style={{ stroke: 'none' }}>
      <circle cx="13" cy="16" r="1.3" />
      <circle cx="17" cy="16" r="1.3" />
      <circle cx="21" cy="16" r="1.3" />
    </g>
  )),

  // ---- Formulas ▸ Defined Names ----
  nameManager: {
    box: 32,
    // the large tag, a small list (blue bullet column) over its lower right
    body: () => <Tag32 />,
    knock: () => <rect x="17.5" y="17.5" width="14" height="13" />,
    badge: () => (
      <>
        <rect className="wd-f-paper" x="19.5" y="19.5" width="10" height="9" />
        <rect
          className="wd-f-blue-soft"
          style={{ stroke: 'none' }}
          x="20"
          y="20"
          width="2.5"
          height="8"
        />
        <path className="wd-s-blue" d="M22.5 19.5v9" />
        <path d="M19.5 22.5h10M19.5 25.5h10" />
      </>
    ),
  },
  defineName: {
    box: 16,
    body: () => <Tag16 />,
  },
  useInFormula: {
    box: 16,
    body: () => <Tag16 x={6.5} y={6.5} />,
    knock: () => <Clear w={1} d={FX16} />,
    badge: () => <path className="wd-s-blue" d={FX16} />,
  },
  createFromSelection: {
    box: 16,
    // a grid with a blue header row, a tag over its lower right
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="2.5" width="12" height="12" />
        <rect
          className="wd-f-blue-soft"
          style={{ stroke: 'none' }}
          x="2"
          y="3"
          width="11"
          height="3.5"
        />
        <path d="M1.5 2.5h12v12h-12zM7.5 6.5v8M1.5 10.5h12" />
        <path className="wd-s-blue" d="M1.5 6.5h12" />
      </>
    ),
    knock: () => <Clear solid w={1} d={TAG_BADGE} />,
    badge: () => (
      <>
        <path className="wd-f-paper" d={TAG_BADGE} />
        <circle style={{ fill: 'currentColor', stroke: 'none' }} cx="11.2" cy="12" r=".7" />
      </>
    ),
  },

  // ---- Formulas ▸ Formula Auditing ----
  tracePrecedents: {
    box: 16,
    // the precedent cell (upper left) feeds the active cell (blue, lower
    // right): the blue arrow leaves a dot and ends at the active cell
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="5" height="4" />
        <rect className="wd-f-blue-soft" x="8.5" y="9.5" width="6" height="5" />
        <g className="wd-s-blue">
          <path d="M4 3.5V12h3M5.5 10.5 7 12l-1.5 1.5" />
        </g>
        <circle className="wd-f-blue-mark" style={{ stroke: 'none' }} cx="4" cy="3.5" r="1.2" />
      </>
    ),
  },
  traceDependents: {
    box: 16,
    // the active cell (blue, upper left) feeds a dependent cell (lower
    // right): the arrow leaves the active cell across, then down into it
    body: () => (
      <>
        <rect className="wd-f-blue-soft" x="1.5" y="1.5" width="6" height="5" />
        <rect className="wd-f-paper" x="9.5" y="10.5" width="5" height="4" />
        <g className="wd-s-blue">
          <path d="M4.5 4H12v4.5M10.5 7 12 8.5 13.5 7" />
        </g>
        <circle className="wd-f-blue-mark" style={{ stroke: 'none' }} cx="4.5" cy="4" r="1.2" />
      </>
    ),
  },
  removeArrows: {
    box: 16,
    // a blue trace arrow, a red × at its tip
    body: () => (
      <>
        <path className="wd-s-blue" d="M2.5 3v7H9M7.5 8.5 9 10l-1.5 1.5" />
        <circle className="wd-f-blue-mark" style={{ stroke: 'none' }} cx="2.5" cy="3" r="1.2" />
      </>
    ),
    badge: () => (
      <path className="wd-s-red" style={{ strokeWidth: 1.5 }} d="M11.5 11.5l3 3M14.5 11.5l-3 3" />
    ),
  },
  showFormulas: {
    box: 32,
    // the page ruled corner to corner, a large fx over its lower right
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M6.5 29.5 25.5 8.5" />
      </>
    ),
    knock: () => (
      <g transform={FX_SMALL}>
        <Clear w={1 / 0.62} d={FX} />
      </g>
    ),
    badge: () => (
      <g transform={FX_SMALL}>
        <path style={{ strokeWidth: 1 / 0.62 }} d={FX} />
      </g>
    ),
  },
  errorChecking: {
    box: 32,
    // an orange warning triangle with an ink "!", a green check at its lower right
    body: () => (
      <>
        <path className="wd-f-orange" d="M15 3.5 27.5 26.5h-25z" />
        <path style={{ strokeWidth: 1.8 }} d="M15 10.5v8.5M15 22.3v.2" />
      </>
    ),
    knock: () => <Clear d={CHECK} />,
    badge: () => <path className="wd-s-green" style={MARK} d={CHECK} />,
  },
  watchWindow: {
    box: 32,
    // a window with a grey title bar, blue glasses over its lower right
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="3.5" width="27" height="22" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="3"
          y="4"
          width="26"
          height="3.5"
        />
        <path d="M2.5 7.5h27" />
      </>
    ),
    knock: () => (
      <>
        <circle cx="19.5" cy="26.5" r="5" />
        <circle cx="27" cy="26.5" r="5" />
      </>
    ),
    badge: () => (
      <g className="wd-s-blue" style={{ strokeWidth: 1.3 }}>
        <circle className="wd-f-paper" cx="19.5" cy="26.5" r="3" />
        <circle className="wd-f-paper" cx="27" cy="26.5" r="3" />
        <path d="M22.5 26c.5-.9 1-.9 1.5 0M16.5 26l-1-2.5" />
      </g>
    ),
  },
  workbookLinks: {
    box: 16,
    // the small sheet, a blue chain link over its lower right
    body: () => <Sheet16 />,
    knock: () => <g style={{ strokeWidth: 4.2 }}>{LINKS16}</g>,
    badge: () => (
      <g className="wd-s-blue" style={{ strokeWidth: 1.2 }}>
        {LINKS16}
      </g>
    ),
  },

  // ---- Formulas ▸ Calculation ----
  calcOptions: {
    box: 32,
    body: () => <Calc32 />,
  },
  calcNow: {
    box: 16,
    body: () => <Calc16 />,
  },
  calcSheet: {
    box: 16,
    // the small sheet, a calculator over its lower right
    body: () => <Sheet16 />,
    knock: () => <rect x="6.5" y="5.5" width="10" height="12" />,
    badge: () => (
      <>
        <rect className="wd-f-paper" x="8.5" y="7.5" width="6" height="8" />
        <rect className="wd-f-blue" style={{ stroke: 'none' }} x="10" y="9" width="3" height="1" />
        <g style={{ fill: 'currentColor', stroke: 'none' }}>
          <rect x="10" y="11" width="1" height="1" />
          <rect x="12" y="11" width="1" height="1" />
          <rect x="10" y="13" width="1" height="1" />
          <rect x="12" y="13" width="1" height="1" />
        </g>
      </>
    ),
  },

  // ---- View ▸ Workbook Views ----
  viewNormal: {
    box: 32,
    body: () => <Sheet32 />,
  },
  viewPageBreak: {
    box: 32,
    // the sheet, blue dashed page breaks along a column and a row line
    body: () => (
      <>
        <Sheet32 />
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 2, strokeDasharray: '3 2', strokeLinecap: 'butt' }}
          d="M20 5.5v21M3.5 20h24"
        />
      </>
    ),
  },
  viewPageLayout: {
    box: 32,
    // the page, a ruler along its head and a grid of cells on it
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M9.5 7.5h9M9.5 7.5v2M12.5 7.5v1M15.5 7.5v2M18.5 7.5v1" />
        <Grid x={9.5} y={13.5} w={12} h={12} cols={3} rows={3} />
      </>
    ),
  },
  // ---- View ▸ Zoom ----
  zoomSelection: {
    box: 32,
    // the sheet with a blue 2 x 2 selection, a magnifier over its lower right
    body: () => (
      <>
        <Sheet32 />
        <rect className="wd-f-blue-soft wd-s-blue" x="3.5" y="5.5" width="16" height="14" />
        <path style={GREY} d="M11.5 6v13M4 12.5h15" />
      </>
    ),
    knock: () => (
      <>
        <circle cx="21.5" cy="21.5" r="7" />
        <Clear w={2} d="M25 25l4 4" />
      </>
    ),
    badge: () => (
      <>
        <circle className="wd-f-paper" cx="21.5" cy="21.5" r="5" />
        <path style={{ strokeWidth: 2 }} d="M25 25l4 4" />
      </>
    ),
  },
  focusCell: {
    box: 16,
    // a 3 x 3 grid, the active centre cell outlined in blue and its row and
    // column tinted
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="2.5" width="12" height="12" />
        <g className="wd-f-blue-soft" style={{ stroke: 'none' }}>
          <rect x="2" y="6.5" width="11" height="4" />
          <rect x="5.5" y="3" width="4" height="11" />
        </g>
        <rect
          className="wd-f-paper"
          style={{ stroke: 'none' }}
          x="5.5"
          y="6.5"
          width="4"
          height="4"
        />
        <path d="M1.5 2.5h12v12h-12zM5.5 2.5v12M9.5 2.5v12M1.5 6.5h12M1.5 10.5h12" />
        <rect className="wd-s-blue" style={{ strokeWidth: 2 }} x="5" y="6" width="5" height="5" />
      </>
    ),
  },
  // ---- View ▸ Window ----
  freezePanes: {
    box: 32,
    // the sheet, its top row and left column frozen in blue, a blue
    // snowflake over its top-left corner
    body: () => (
      <>
        <Sheet32 />
        <g className="wd-f-blue-soft" style={{ stroke: 'none' }}>
          <rect x="4" y="6" width="23" height="6.5" />
          <rect x="4" y="12.5" width="7.5" height="13.5" />
        </g>
        <path d="M11.5 6v6.5M19.5 6v6.5M4 19.5h7.5" />
        <path className="wd-s-blue" style={{ strokeWidth: 1.5 }} d="M3.5 12.5h24M11.5 12.5v14" />
      </>
    ),
    knock: () => <Clear w={1.5} d={SNOW} />,
    badge: () => <path className="wd-s-blue" style={{ strokeWidth: 1.5 }} d={SNOW} />,
  },
} satisfies Record<string, Glyph>
